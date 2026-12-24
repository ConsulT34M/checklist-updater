"""자동화 상태: 항목마다 '자동 반영 / 검토 필요 / 판단 불가'를 붙인다.

상태는 실행을 멈추는 장치가 아니라 결과를 설명하는 표시다. 도구는 어떤 상태든 끝까지 돌고,
사람은 이 표시를 보고 어디부터 확인할지 정한다. 반영본(색 없는 파일)에서는 '자동 반영' 항목만
색을 지워 확정하고, 나머지는 검토용과 같은 색 표시를 남긴다.

기준은 AI가 스스로 매긴 확신도가 아니라 코드로 확인되는 사실이다.

    판단 불가   AI 답이 없다 / 법제처 조회가 안 된 조문이 있다 / 답의 번호표나 인용 id가 자료와 맞지 않는다 /
                고칠 문구를 칸에서 찾지 못했다 / 처벌 수준 값이 근거 조문 줄에 없거나 그 줄이 다른 법의 조문이다 /
                AI가 처벌 수준을 판단하지 못했다
    검토 필요   코드 검증은 통과했지만 사람이 정할 것이 남았다: AI가 반영 전에 확인하라고 한 것이 있다 /
                없어지거나 옮겨 간 조문이 있다 / 항목을 지울지 정해야 한다 / 글자 대조로만 바꾼 줄이 미덥지 않다 /
                그대로 둔 문장 뒤에 현행 조문에는 글(단서·예외)이 더 붙어 있다
    자동 반영   위에 하나도 걸리지 않았다
"""
import re

AUTO, REVIEW, UNRESOLVED = "자동 반영", "검토 필요", "판단 불가"
STATUSES = (AUTO, REVIEW, UNRESOLVED)
MOVED_TYPES = ("근거 소멸", "번호 이동")

# 금액·기간·비율: "3천만원", "50억원", "1억5천만원", "2년", "100분의 3"
# 금액은 "1억5천만원"처럼 단위가 여러 번 나와도 '원'까지 통째로 읽는다(끝의 "5천만원"만 읽으면 다른 금액과 같다고 보게 된다).
# 숫자 중간이나 "제75조"의 숫자에서는 읽기 시작하지 않는다("제75조 3천만원"을 "75조3천만원"으로 읽지 않도록).
_UNIT = "조억만천백십"
_NUM = re.compile(
    rf"(?<![제\d,])(?:"
    rf"(?:\d[\d,]*\s*[{_UNIT}]+\s*)*\d[\d,]*\s*[{_UNIT}]*\s*원"  # 금액: (숫자+단위)가 이어지다 '원'으로 끝남
    rf"|\d[\d,]*\s*(?:분의\s*\d[\d,]*|년|개월|배))")  # 비율·기간·배수
_LAW_SUB = (("개법", "개인정보"), ("신법", "신용정보"))


def squash(s):
    return re.sub(r"\s+", "", s or "")


def law_sub(name):
    """규정 이름이 처벌 수준 칸의 어느 쪽(개법/신법)인지."""
    n = squash(name)
    return next((sub for sub, word in _LAW_SUB if word in n), None)


def mentions(kind, text):
    """처벌 조문 줄이 그 종류의 처벌을 정하고 있는가. 징역·벌금·과태료는 "…이하의 징역"처럼 적힌 줄만 센다."""
    t = squash(text)
    return "과징금" in t if kind == "과징금" else f"이하의{kind}" in t


def check_value(kind, value, texts):
    """처벌 수준 칸에 넣을 값이 근거 줄에 실제로 있는지 본다. 반환: (통과 여부, 통과하지 못한 까닭)

    어느 항·호가 이 항목에 해당하는지는 AI가 고르고, 코드는 고른 줄에 그 값이 적혀 있는지만 확인한다.
    징역·벌금·과태료는 "3천만원 이하의 과태료"처럼 값과 종류가 붙어 있어야 하고, 과징금은 문장 모양이
    여러 가지라 값 안의 숫자(100분의 3, 50억원 등)가 모두 있고 '과징금'이라는 말이 있으면 통과시킨다.
    숫자는 값과 근거 줄에서 같은 방법으로 통째로 읽어 통째로 견준다. 일부만 같은 것(100분의 3 ↔ 100분의 30,
    5천만원 ↔ 1억5천만원)은 다른 값이다. 값의 금액을 끝까지 읽지 못했으면 통과시키지 않는다.
    """
    if not texts:
        return False, "근거 줄 번호표가 없습니다."
    src = "|".join(squash(t) for t in texts)  # 줄 사이에는 표시를 넣어, 숫자가 두 줄에 걸쳐 읽히지 않게 한다
    value = value or ""
    found = list(_NUM.finditer(value))
    if not found:
        return False, "값에 근거 줄과 대조할 숫자가 없습니다."
    for m in found:
        # 읽은 금액 바로 앞에 한글로 적은 단위가 남아 있으면("일억5천만원"의 "억") 금액의 뒷부분만 읽은 것이다
        head = value[:m.start()].rstrip()
        if m.group(0).endswith("원") and head[-1:] and head[-1] in _UNIT and not head[-2:-1].isdigit():
            return False, "값의 금액을 끝까지 읽지 못했습니다: " + squash(head[-4:] + m.group(0))
    in_src = [(m.group(0), m.end()) for m in _NUM.finditer(src)]
    for t in (squash(m.group(0)) for m in found):
        # 징역·벌금·과태료는 숫자 바로 뒤에 "이하의 과태료"가 붙어 있어야 한다. 과징금은 뒤에 붙는 말이 정해져 있지 않다
        tail = "" if kind == "과징금" else f"이하의{kind}"
        if not any(s == t and src.startswith(tail, end) for s, end in in_src):
            return False, "근거 줄에서 찾지 못한 값: " + (t if kind == "과징금" else f"{t} 이하의 {kind}")
    if kind == "과징금" and "과징금" not in src:
        return False, "근거 줄이 과징금 조항이 아닙니다."
    return True, ""


def check_law(sub, rows):
    """처벌 수준 칸의 법(개법/신법)과 근거 줄의 법이 같은지 본다. 반환: (통과 여부, 통과하지 못한 까닭)

    rows: AI가 근거로 짚은 줄 [{rule, label, text, …}]. 값이 줄에 적혀 있어도, 그 줄이 다른 법의 조문이면
    이 칸의 근거가 될 수 없다. 칸이나 줄이 어느 법인지 알 수 없으면 따지지 않는다.
    """
    if sub not in {s for s, _ in _LAW_SUB}:
        return True, ""
    other = list(dict.fromkeys(f"{r.get('rule', '')} {r.get('label', '')}".strip() for r in rows
                               if law_sub(r.get("rule")) not in (None, sub)))
    if other:
        return False, "근거 줄이 이 칸과 다른 법의 조문입니다: " + ", ".join(other)
    return True, ""


def check_clear(kind, before, after):
    """처벌 수준 칸을 비워도 되는지 본다. before/after: 그 법의 처벌 조문 줄(원본 / 현행화한 뒤).

    원래는 그 처벌이 처벌 조문 칸에 있었고 현행화한 뒤에는 남아 있지 않을 때만 통과시킨다.
    """
    if any(mentions(kind, t) for t in after):
        return False, f"처벌 조문 칸에 {kind} 조항이 남아 있습니다."
    if not any(mentions(kind, t) for t in before):
        return False, f"처벌 조문 칸에 {kind} 조항이 원래 없어, 값을 비울 근거를 확인하지 못했습니다."
    return True, ""


def checks_of(answer):
    """답의 확인사항을 (반영을 막는 것, 참고)로 나눠 돌려준다. 옛 형식의 human_check는 모두 참고로 본다."""
    c = (answer or {}).get("checks") or {}
    return list(c.get("blocking") or []), list(c.get("notes") or []) + list((answer or {}).get("human_check") or [])


def _some(items, n=3):
    items = [str(x) for x in items]
    return ", ".join(items[:n]) + (f" 외 {len(items) - n}건" if len(items) > n else "")


def classify(judgment, facts):
    """항목 하나의 상태와 까닭을 정한다. 반환: (상태, [까닭])

    judgment: 판단 파일의 그 항목(없으면 None)
    facts: 엑셀 반영 단계가 확인한 사실
        no_judgment   AI 판단을 쓰지 못한 까닭(문장). 판단이 있으면 빈 문자열
        edit_fail     칸에서 찾지 못한 문구 수정 ["H46: 까닭", …]
        fix_fail      근거 줄에서 확인하지 못한 처벌 수준 값 ["V46: 까닭", …]
        cell_fail     반영하지 못한 칸 ["N46: 까닭", …]
        lookup_fail   법제처 조회가 안 된 조문 인용 ["N46 제29조", …]
        moved         없어지거나 옮겨 간 조문 ["Q46 제5조", …]
        code_checks   글자 대조로만 바꿔 확인이 필요한 곳 ["N46 제29조: 까닭", …]
        changed       이 항목에서 바뀌는 칸 수
    """
    # 법제처 조회가 안 된 조문이 있으면 자료가 덜 된 것이므로, AI 답이 있어도 '자동 반영'이나 '검토 필요'로 올리지 않는다
    lookup = facts.get("lookup_fail") or []
    bad = [f"법제처 조회가 안 된 조문 인용이 {len(lookup)}건 있어 이 항목은 확인이 덜 됐습니다. 잠시 뒤 다시 실행하세요: " + _some(lookup)] if lookup else []
    if not judgment:
        return UNRESOLVED, [facts.get("no_judgment") or "AI 판단이 없습니다. 점검항목·상세 설명·진단 기준·처벌 수준 칸은 확인하지 않았습니다."] + bad
    answer = judgment.get("answer") or {}
    if judgment.get("problems"):
        bad.append("AI 답이 보낸 자료와 맞지 않습니다: " + _some(judgment["problems"]))
    if facts.get("cell_fail"):
        bad.append("반영하지 못한 칸이 있습니다: " + _some(facts["cell_fail"]))
    if facts.get("edit_fail"):
        bad.append(f"문구 수정 {len(facts['edit_fail'])}곳을 칸에서 찾지 못해 넣지 않았습니다: " + _some(facts["edit_fail"]))
    if facts.get("fix_fail"):
        bad.append(f"처벌 수준 값 {len(facts['fix_fail'])}곳을 근거 조문에서 확인하지 못해 넣지 않았습니다: " + _some(facts["fix_fail"]))
    pen = answer.get("penalty") or {}
    if pen.get("needs_fix") == "판단 불가":
        bad.append("AI가 처벌 수준을 판단하지 못했습니다: " + (pen.get("note") or "까닭을 적지 않음"))
    if bad:
        return UNRESOLVED, bad

    blocking, _ = checks_of(answer)
    why = []
    if blocking:
        why.append(f"AI가 반영 전에 확인하라고 한 것이 {len(blocking)}건 있습니다: " + blocking[0] + (" …" if len(blocking) > 1 else ""))
    if answer.get("verdict") == "삭제 검토":
        why.append("근거가 모두 없어져, 항목을 지울지 사람이 정해야 합니다.")
    if facts.get("moved"):
        why.append(f"없어지거나 옮겨 간 조문이 {len(facts['moved'])}건 있습니다. 대신 실은 근거가 맞는지 확인하세요: " + _some(facts["moved"]))
    if facts.get("code_checks"):
        why.append(f"글자 대조만으로 처리한 곳 가운데 확인할 것이 {len(facts['code_checks'])}건 있습니다: " + _some(facts["code_checks"]))
    if why:
        return REVIEW, why
    return AUTO, ["코드 검증을 통과했습니다." if facts.get("changed") else "고칠 것이 없습니다."]
