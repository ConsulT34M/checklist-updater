"""체크리스트 현행화 엑셀 반영: 대조 결과와 AI 판단을 원본 체크리스트에 써 넣는다.

    python apply.py "체크리스트.xlsx" out\\현행화_결과_20261222.json
    python apply.py "체크리스트.xlsx" out\\현행화_결과_20261222.json --judgments out\\현행화_판단_20261222.json

만드는 것(원본 파일은 고치지 않는다):
    out\\현행화_체크리스트_검토용_날짜.xlsx   바뀐 곳을 색으로 표시한 것. 파랑 = 추가·수정, 빨강 = 삭제 대상
    out\\현행화_체크리스트_날짜.xlsx          반영본. '자동 반영' 항목만 색을 지워 확정하고(빨강은 지우고 파랑은 보통 글자로),
                                             나머지 항목은 검토용과 같은 색 표시를 남긴다. --final all이면 모두 확정한다
    리포트 엑셀의 '자동화 결과' 시트           항목마다 자동 반영 / 검토 필요 / 판단 불가와 그 까닭(automation.py)
    리포트 엑셀의 '체크리스트 변경 내역' 시트   무엇을 무엇으로 왜 바꿨는지

무엇을 바꾸는가:
    법령 열 머리글의 시행일             → 현행 시행일
    근거 조문 칸, 처벌 조문 칸           → 법제처 현행 원문(어떤 줄을 실을지는 AI 판단이 있으면 그것을, 없으면 글자 대조 결과를 따른다)
    점검항목·상세 설명·진단 기준, 처벌 수준 칸 → AI 판단이 있을 때만. 문구는 칸에서 찾아진 것만, 처벌 수준 값은
                                             AI가 짚은 근거 조문 줄에 그 값이 실제로 있을 때만 써 넣는다

체크리스트 시트에서 바뀐 셀만 새로 쓰고 나머지(표지, 그림, 서식, 다른 시트)는 원본 바이트 그대로 둔다.
"""
import argparse
import hashlib
import io
import json
import re
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import openpyxl  # noqa: E402
from lxml import etree  # noqa: E402

import automation  # noqa: E402
from automation import AUTO  # noqa: E402
from compare import V_ERR, clean_unit, norm, sim, units_of  # noqa: E402
from extract import BYL, HEAD, TAG, duplicate_message, sheet_fingerprint  # noqa: E402

K, A, D = "keep", "add", "del"
BLUE, RED = "FF0000FF", "FFFF0000"
LIGHT_BLUE, LIGHT_RED = "FF66CCFF", "FFFF9999"  # 글자가 흰색인(배경이 어두운) 칸에서 쓰는 밝은 색
HARD_DEAD = {"조문 삭제", "규정 없음", "조문 없음"}   # 조문이나 규정 자체가 없어진 경우
V_REPLACED, V_CHANGED = "번호는 같고 내용이 다름", "문장 바뀜"
FIELD_COL = {"점검항목": "점검항목", "상세 설명": "상세설명", "진단 기준": "진단기준"}
BY_CODE = "법제처 현행 원문 (글자 대조)"
BY_AI_PICK = "법제처 현행 원문 (실을 줄은 AI가 고름)"
BY_AI = "AI 제안"

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
HDR_DATE = re.compile(r"\(\s*['’‘`]?\s*\d{2,4}\s*\.\s*\d{1,2}\s*\.\s*\d{1,2}\s*\.?\s*시행\s*\)")
_BAD_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


# ---------------------------------------------------------------- 근거 조문 칸·처벌 조문 칸

def parse_cell(text, penalty):
    """원본 셀을 [{"raw": [줄]} | 조문 블록] 순서로 나눈다. 블록의 수와 순서는 extract의 split_cell / split_penalty와 같다."""
    segs, cur = [], None
    for line in str(text).split("\n"):
        if penalty and line.strip() and TAG.match(line):
            segs.append({"raw": [line]})
            cur = None
            continue
        m = HEAD.match(line) if line.strip() else None
        if m:
            cur = {"no": int(m.group(1)), "branch": m.group(2) or "", "head": line[:m.end()], "inline": line[m.end():],
                   "body": [], "byl": []}
            segs.append(cur)
        elif cur is None:
            segs.append({"raw": [line]})
        elif not penalty and (cur["byl"] or (line.strip() and BYL.match(line))):
            cur["byl"].append(line)
        else:
            cur["body"].append(line)
    return segs


def _split_tail(body):
    """본문 끝의 빈 줄을 떼어 낸다(블록 사이 간격을 그대로 두기 위해)."""
    n = len(body)
    while n and not body[n - 1].strip():
        n -= 1
    return body[:n], body[n:]


def _byl_lines(blk, res, log):
    """셀에 붙여 넣은 별표 내용: 별표 원문 파일과 다른 줄은 원문 줄로 바꾼다."""
    pairs = {norm(p["old"]): p for p in ((res.get("byl") or {}).get("pairs") or [])}
    out = []
    for raw in blk["byl"]:
        p = pairs.get(norm(raw)) if raw.strip() else None
        if p and p["new"]:
            out.append([(raw[:len(raw) - len(raw.lstrip())] + p["new"].strip(), A)])  # 원본 줄의 들여쓰기를 살린다
            log.add(res["code"], res["cell"], "근거 조문(별표)", f"{res['rule']} 별표 {res['byl_no']}", raw.strip(), p["new"].strip(),
                    "별표 원문 파일 (글자 대조)", f"유사도 {p['score']:.2f}" + (" - 낮음, 확인 필요" if p["score"] < 0.7 else ""),
                    check=p["score"] < 0.7)
        else:
            if p:
                log.add(res["code"], res["cell"], "근거 조문(별표)", f"{res['rule']} 별표 {res['byl_no']}", raw.strip(), "(그대로 둠)",
                        "별표 원문 파일 (글자 대조)", "별표 원문 파일에서 대응하는 줄을 찾지 못했습니다. 직접 확인하세요.", check=True)
            out.append([(raw, K)])
    return out


def _tagno(tag):
    m = re.search(r"-(\d+)$", tag or "")
    return int(m.group(1)) if m else None


def plan_lines(p):
    """계획 하나를 줄 목록으로 편다. 조문 블록은 제목과 첫 문장을 원본처럼 한 줄에 두거나(inline) 따로 둔다."""
    pre = p.get("pre", [])
    if "units" not in p:
        return pre + p["lines"]
    units = p["units"]
    if p["inline"] and units:
        return pre + [p["head"] + [units[0]]] + [[u] for u in units[1:]]
    return pre + [p["head"]] + [[u] for u in units]


def _insert_in_order(dst, text, hint):
    """옮겨 온 줄을 조문 안의 순서(항·호 순)에 맞는 자리에 끼운다."""
    order = dst["cur_index"]
    idx = order.get(norm(text), hint if dst.get("by_tag") else None)
    units, pos = dst["units"], None
    if idx is not None:
        order.setdefault(norm(text), idx)
        for i, (t, k) in enumerate(units):
            j = order.get(norm(t)) if k != D else None
            if j is not None and j > idx:
                pos = i
                break
    if pos is None:  # 순서를 알 수 없거나 맨 뒤이면 살아 있는 마지막 줄 다음에 둔다
        pos = max((i + 1 for i, (_, k) in enumerate(units) if k != D), default=0)
    units.insert(pos, (text, A))


def added_tail(line, cur_units, block=()):
    """인용한 줄이 현행 문장 하나의 앞부분과 똑같고 그 뒤에 글이 더 이어지면, 더 붙은 글을 돌려준다(없으면 빈 글자).

    "…하여야 한다." 뒤에 "다만, …" 같은 단서가 붙은 경우다. 인용한 줄이 현행 조문 안에 그대로 있어서 글자 대조로는
    '그대로'로 보이므로 따로 찾는다. 기준은 '현행 조문에서 그 자리가 문장의 끝인가'다. 체크리스트가 마침표 없이
    적은 줄("…영구 삭제")도 현행에서 바로 뒤가 마침표면 본다. 문장 중간에서 줄만 바꿔 적은 발췌("…대통령령으로 정하는"
    다음 줄에 "기간 동안…")는 바로 뒤가 마침표가 아니므로 세지 않는다.
    cur_units는 개정 표시를 뗀(clean_unit) 현행 문장들, block은 같은 조문 인용에 적힌 줄들이다(붙은 글이 이미
    다른 줄에 적혀 있으면 빠진 것이 아니다).
    """
    nl = norm(line)
    if len(nl) < 8:
        return ""
    for u in cur_units:
        nu = norm(u)
        if len(nu) > len(nl) and nu.startswith(nl):
            k = next(k for k in range(1, len(u) + 1) if len(norm(u[:k])) >= len(nl))
            rest = u[k:].strip()
            if not nl.endswith("."):
                if not rest.startswith("."):
                    return ""
                rest = rest[1:].strip()
            head = norm(rest)[:25]
            if not head or any(head in norm(b) for b in block):
                return ""
            return rest
    return ""


def note_tail(log, code, cell, kind, target, line, cur_units, block=()):
    """그대로 두는 줄 뒤에 현행 조문에는 글이 더 있으면 변경 내역에 적고, 사람이 확인할 곳으로 올린다."""
    tail = added_tail(line, cur_units, block)
    if tail:
        log.add(code, cell, kind, target, line.strip(), "(그대로 둠)", BY_CODE,
                "인용한 문장은 현행 조문에 그대로 있지만, 현행 조문에는 그 뒤에 글이 더 있습니다: \""
                + (tail if len(tail) <= 200 else tail[:200] + "…") + "\" 단서나 예외라면 이 칸에도 넣을지 확인하세요.", check=True)


def plan_block(blk, res, ai, is_pen, col_of_rule, moves, log):
    """조문 인용 하나를 어떻게 다시 쓸지 정한다.

    반환: 살릴 조문은 {"key", "head", "units", "inline", "cur_index", "tail", …}, 지울 조문은 {"key", "lines", "tail", "dead": True, …}
    """
    code, cell, label = res["code"], res["cell"], res["label"]
    kind = "처벌 조문" if is_pen else "근거 조문"
    target = f"{res['rule']} {label}({res['title']})"
    body, blank_tail = _split_tail(blk["body"])
    olds = [l.strip() for l in [blk["inline"]] + body if l.strip()]
    picked = (ai or {}).get("lines") or []
    hard_dead = res["verdict"] in HARD_DEAD
    same = (lambda p: (not hard_dead) and p["rule"] == res["official"] and p["label"] == label)
    own, other = [p["text"] for p in picked if same(p)], [p for p in picked if not same(p)]
    # 현행 조문에서 각 줄이 몇 번째인지(옮겨 온 줄을 순서에 맞게 끼울 때 쓴다)
    cur_units = [clean_unit(u) for u in units_of(res.get("cur_text") or "", res.get("kind") or "law")]
    cur_index = {norm(u): i for i, u in enumerate(cur_units)}
    own.sort(key=lambda u: cur_index.get(norm(u), 10 ** 6))
    ai_type = (ai or {}).get("type")
    ai_note = " / ".join(x for x in ((ai or {}).get("note"), f"대신 쓸 근거: {ai['replacement']}" if (ai or {}).get("replacement") else "") if x)

    if own:
        mode = "rebuild"
    elif hard_dead or res["verdict"] == V_REPLACED:
        mode = "dead"
    elif ai_type in ("근거 소멸", "번호 이동") and res["verdict"] == V_CHANGED:
        mode = "dead"
    elif res["verdict"] == V_CHANGED:
        mode = "pair"
    else:
        mode = "keep"
        if ai_type in ("근거 소멸", "번호 이동") and not other:
            log.add(code, cell, kind, target, "", "(그대로 둠)", BY_AI,
                    f"AI는 '{ai_type}'으로 보았지만 인용한 문장이 현행 조문에 그대로 있어 지우지 않았습니다. {ai_note}", check=True)

    inline = bool(blk["inline"].strip())  # 원본이 조문 제목과 첫 문장을 한 줄에 적었는가
    plan = {"key": (res["official"], label), "dead": mode == "dead", "sep": bool(blank_tail), "inline": inline, "lines": [], "tail": []}
    title_changed = bool(res.get("title_changed") and res.get("cur_title")) and mode != "dead"
    head = [(f"{label}({res['cur_title']})" + (" " if inline else ""), A)] if title_changed else [(blk["head"], K)]

    if mode == "dead":
        plan["lines"] = [[(blk["head"] + blk["inline"], D)]] + [[(l, D)] for l in body]
        plan["tail"] = [[(l, D)] for l in blank_tail + blk["byl"]]
        why = res["explain"] + (f" 제목이 비슷한 현행 조문 후보: {res['move']['rule']} {res['move']['label']}({res['move']['title']})"
                                if res.get("move") and not picked else "")
        log.add(code, cell, kind, target, "\n".join(olds) or "(조문 제목만)", "(삭제)", BY_AI if (ai and not hard_dead) else BY_CODE,
                " / ".join(x for x in (why, ai_note) if x))
    else:
        if mode == "rebuild":
            old_n = {norm(o) for o in olds}
            units, seen = [], set()
            for u in own:
                if norm(u) not in seen:
                    seen.add(norm(u))
                    units.append((u, K if norm(u) in old_n else A))
            replaced = set()
            for u, k in units:
                if k == A:
                    best = max(((sim(o, u), o) for o in olds if norm(o) not in seen), default=(0.0, ""))
                    before = best[1] if best[0] >= 0.5 else ""
                    replaced.add(norm(before))
                    log.add(code, cell, kind, target, before or "(없던 줄)", u, BY_AI_PICK, ai_note)
            for o in olds:
                if norm(o) not in seen and norm(o) not in replaced:
                    units.append((o, D))
                    log.add(code, cell, kind, target, o, "(삭제)", BY_AI_PICK, "현행 조문에서 고른 줄에 대응하는 문장이 없습니다. " + ai_note)
        elif mode == "pair":
            pairs = {norm(p["old"]): p for p in res["pairs"]}
            written = olds + [clean_unit(p["new"]) for p in res["pairs"] if p.get("new")]  # 이 칸에 이미 있거나 곧 들어갈 글
            units, seen = [], set()
            for raw in ([blk["inline"]] if blk["inline"].strip() else []) + body:
                p = pairs.get(norm(raw)) if raw.strip() else None
                if p is None:
                    units.append((raw, K))
                    if raw.strip():
                        note_tail(log, code, cell, kind, target, raw, cur_units, written)
                    continue
                new = clean_unit(p["new"])
                if new and norm(new) not in seen:
                    seen.add(norm(new))
                    indent = "" if raw is blk["inline"] else raw[:len(raw) - len(raw.lstrip())]  # 원본 줄의 들여쓰기를 살린다
                    units.append((indent + new, A))
                    log.add(code, cell, kind, target, raw.strip(), new, BY_CODE,
                            f"유사도 {p['score']:.2f}" + (" - 낮음, 확인 필요" if p["score"] < 0.7 else ""), check=p["score"] < 0.7)
                elif new:
                    log.add(code, cell, kind, target, raw.strip(), "(삭제)", BY_CODE, "같은 현행 문장이 이미 실려 있어 겹치는 줄을 뺐습니다.")
                    units.append((raw.strip(), D))
                else:
                    units.append((raw.strip(), D))
                    log.add(code, cell, kind, target, raw.strip(), "(삭제)", BY_CODE, "현행 조문에서 대응하는 문장을 찾지 못했습니다. 직접 확인하세요.",
                            check=True)
        else:  # keep
            units = ([(blk["inline"], K)] if inline else []) + [(l, K) for l in body]
            for o in olds:
                note_tail(log, code, cell, kind, target, o, cur_units, olds)
        if mode != "keep" and units and all(k == D for _, k in units):
            # 남는 문장이 하나도 없으면 제목만 남기지 않고 조문 전체를 삭제 대상으로 표시한다
            plan["dead"], head, title_changed = True, [(blk["head"], D)], False
            log.add(code, cell, kind, target, f"{label}({res['title']})", "(삭제)", BY_CODE,
                    "인용한 문장이 현행 조문에 하나도 남지 않아 조문 제목까지 삭제 대상으로 표시했습니다. 직접 확인하세요.", check=True)
        if title_changed:
            log.add(code, cell, kind, target, f"{label}({res['title']})", f"{label}({res['cur_title']})", BY_CODE, "조문 제목이 바뀌었습니다.")
        plan.update(head=head, units=units, cur_index=cur_index)
        if plan["dead"]:  # 더 손댈 일이 없으므로 줄로 굳힌다
            plan["lines"] = plan_lines(plan)
            del plan["units"]
        plan["tail"] = ([[(l, D)] for l in blank_tail + blk["byl"]] if plan["dead"]
                        else [[(l, K)] for l in blank_tail] + _byl_lines(blk, res, log))

    groups = {}
    for p in other:  # 다른 조문·다른 규정에서 고른 줄: 옮겨 실을 곳을 정한다
        groups.setdefault((p["rule"], p["label"], p["title"]), []).append((p["text"], _tagno(p.get("tag"))))
    for (rule, lab, title), texts in groups.items():
        col = None if is_pen else col_of_rule.get(rule)
        moves.append({"code": code, "from": cell, "from_label": f"{res['rule']} {label}", "src": plan, "kind": kind,
                      "cell": cell if (is_pen or not col) else f"{col}{res['row']}", "named": not is_pen and not col,
                      "rule": rule, "label": lab, "title": title, "texts": texts, "note": ai_note})
    return plan


def apply_moves(cell_plans, moves, log, existing):
    """옮겨 실을 줄을 목적지 칸에 넣는다. 그 조문이 이미 실려 있으면 빠진 줄만 보탠다.

    existing(셀): 조문 인용이 없어 계획에 없던 칸의 지금 글(없으면 빈 문자열).
    """
    for mv in moves:
        if mv["cell"] not in cell_plans:  # 인용이 없던 칸: 적혀 있던 글이 있으면 그대로 둔 채 뒤에 붙인다
            old = existing(mv["cell"])
            cell_plans[mv["cell"]] = [{"lines": [[(l, K)] for l in old.split("\n")], "tail": [], "dead": False, "sep": False}] if old else []
        plans = cell_plans[mv["cell"]]
        have = [(t, norm(t)) for p in plans if not p.get("dead") for ln in plan_lines(p) for t, k in ln if k != D and norm(t)]

        def present(u):
            n = norm(u)
            return any(n == hn or (len(n) > 15 and (n in hn or sim(u, ht) >= 0.9)) for ht, hn in have)

        new, taken = [], set()
        for u, no in mv["texts"]:
            if u not in taken and not present(u):
                taken.add(u)
                new.append((u, no))
        where = f"{mv['from']}칸 {mv['from_label']}에서 옮겨 옴"
        if not new:
            log.add(mv["code"], mv["cell"], mv["kind"], f"{mv['rule']} {mv['label']}({mv['title']})", "", "(이미 실려 있음)", BY_AI_PICK,
                    f"{where}. 같은 문장이 이 칸에 이미 있어 더 싣지 않았습니다.")
            continue
        dst = next((p for p in plans if p.get("key") == (mv["rule"], mv["label"]) and not p.get("dead")), None)
        if dst is not None:
            for u, no in new:
                _insert_in_order(dst, u, no)
        else:
            blocks = [p for p in plans if "key" in p]
            inline = sum(1 for p in blocks if p.get("inline")) * 2 > len(blocks)  # 그 칸의 다른 조문과 같은 줄 모양으로 싣는다
            head = (f"「{mv['rule']}」 " if mv["named"] else "") + f"{mv['label']}({mv['title']})" + (" " if inline else "")
            ordered = sorted(new, key=lambda x: (x[1] is None, x[1] or 0))
            block = {"key": (mv["rule"], mv["label"]), "dead": False, "sep": False, "tail": [], "pre": [], "inline": inline, "by_tag": True,
                     "head": [(head, A)], "units": [(u, A) for u, _ in ordered],
                     "cur_index": {norm(u): no for u, no in ordered if no is not None}}
            at = next((i + 1 for i, p in enumerate(plans) if p is mv["src"]), len(plans))
            if any(p.get("sep") for p in plans):  # 조문 사이를 한 줄 띄우는 칸이면 새 조문도 띄운다
                prev = plans[at - 1] if at else None
                if prev is not None and not (prev["tail"] and not "".join(t for t, _ in prev["tail"][-1]).strip()):
                    block["pre"] = [[("", K)]]
                if at < len(plans):
                    block["tail"] = [[("", K)]]
            plans.insert(at, block)
        log.add(mv["code"], mv["cell"], mv["kind"], f"{mv['rule']} {mv['label']}({mv['title']})", "(없던 줄)", "\n".join(u for u, _ in new), BY_AI_PICK,
                " / ".join(x for x in (where, mv["note"]) if x))


def render_lines(plans, final):
    """칸 하나의 계획을 [(글, 종류)]로 편다. final이면 삭제 대상은 빼고 나머지는 보통 글자로 낸다."""
    lines = [ln for p in plans for ln in plan_lines(p) + p["tail"]]
    if final:
        texts = []
        for ln in lines:
            if any(k == D for _, k in ln) and not any(k != D for _, k in ln):
                continue  # 통째로 지워지는 줄
            texts.append("".join(t for t, k in ln if k != D).rstrip())
        out = []
        for t in texts:  # 블록이 빠지면서 생긴 겹친 빈 줄을 정리한다
            if t.strip() or (out and out[-1].strip()):
                out.append(t)
        while out and not out[-1].strip():
            out.pop()
        text = "\n".join(out)
        return [(text, K)] if text else []
    segs = []
    for i, ln in enumerate(lines):
        if i:
            segs.append(("\n", K))
        segs += [(t, k) for t, k in ln if t]
    return _merge(segs)


def _merge(segs):
    out = []
    for t, k in segs:
        if not t:
            continue
        if out and out[-1][1] == k:
            out[-1] = (out[-1][0] + t, k)
        else:
            out.append((t, k))
    return out


# ---------------------------------------------------------------- 점검항목·상세 설명·진단 기준

_LOOSE = {"·": "[·ㆍ・]", "ㆍ": "[·ㆍ・]", "・": "[·ㆍ・]", '"': '["“”]', "“": '["“”]', "”": '["“”]', "'": "['‘’]", "‘": "['‘’]", "’": "['‘’]"}


def _find(segs, needle):
    """keep 조각 안에서 needle이 나오는 곳을 모두 찾는다. 글자 그대로 없으면 띄어쓰기·가운뎃점·따옴표 차이를 봐 준다."""
    hits = [(i, m.start(), m.end()) for i, (t, k) in enumerate(segs) if k == K for m in re.finditer(re.escape(needle), t)]
    if hits or not norm(needle):
        return hits
    chars = [c for c in needle if not c.isspace()]
    # 줄을 넘겨서 문구를 찾으면 서로 다른 문장을 합쳐 바꾸게 되므로
    # 공백은 줄바꿈을 제외한 공백만 허용한다.
    pat = re.compile(r"[^\S\r\n]*".join(_LOOSE.get(c, re.escape(c)) for c in chars))
    return [(i, m.start(), m.end()) for i, (t, k) in enumerate(segs) if k == K for m in pat.finditer(t)]


def apply_edits(text, edits):
    """AI가 낸 문구 수정을 셀 글에 적용한다. 반환: ([(글, 종류)], [(수정, 반영 여부, 메모)])"""
    segs, report = [(text, K)], []
    for e in edits:
        old, new, after = (e.get("old") or ""), (e.get("new") or "").strip(), (e.get("after") or "")
        ins = (e.get("new") or "").strip("\n").rstrip()  # 새로 끼워 넣는 줄은 앞의 들여쓰기를 살린다
        if "\n" in old or "\r" in old or "\n" in after or "\r" in after:
            report.append((e, False, "기존 문구와 삽입 위치는 한 줄이어야 합니다."))
            continue
        if old.strip():
            hits = _find(segs, old.strip())
            if len(hits) != 1:
                report.append((e, False, "기존 문구를 칸에서 찾지 못했습니다." if not hits else f"기존 문구가 칸에 {len(hits)}번 나와 어느 곳인지 정하지 못했습니다."))
                continue
            i, a, b = hits[0]
            t = segs[i][0]
            segs[i:i + 1] = [(t[:a], K), (t[a:b], D)] + ([(new, A)] if new else []) + [(t[b:], K)]
            report.append((e, True, ""))
        elif new:
            hits = _find(segs, after.strip()) if after.strip() else []
            if after.strip() and len(hits) != 1:
                if not hits:
                    note = "넣을 기준 문구를 칸에서 찾지 못했습니다."
                else:
                    note = f"넣을 기준 문구가 칸에 {len(hits)}번 나와 위치를 정하지 못했습니다."
                report.append((e, False, note))
                continue
            note = ""
            if hits:
                i, _, b = hits[0]
                t = segs[i][0]
                cut = t.find("\n", b)
                if cut < 0:  # 그 줄이 이 조각에서 끝나지 않으면 조각 끝에 붙인다
                    cut = len(t)
                segs[i:i + 1] = [(t[:cut], K), ("\n" + ins, A), (t[cut:], K)]
            else:
                segs.append(("\n" + ins, A))
                note = "넣을 곳으로 적은 문구를 찾지 못해 칸의 맨 끝에 넣었습니다." if after.strip() else ""
            report.append((e, True, note))
        else:
            report.append((e, False, "바꿀 내용이 비어 있습니다."))
        segs = [(t, k) for t, k in segs if t]
    return _merge(segs), report


def render_flat(segs, final):
    if not final:
        return _merge(segs)
    text = "".join(t for t, k in segs if k != D)
    text = re.sub(r"[ \t]+\n", "\n", re.sub(r"\n{3,}", "\n\n", text)).strip("\n")
    return [(text, K)] if text.strip() else []


# ---------------------------------------------------------------- 전체 계획

class Log(list):
    def __init__(self):
        super().__init__()
        self.checks = {}  # 항목코드 → 글자 대조만으로 바꿔서 사람이 확인해야 하는 곳

    def add(self, code, cell, kind, target, before, after, basis, note="", check=False):
        self.append([code, cell, kind, target, before, after, basis, (note or "").strip(" /")])
        if check:
            self.checks.setdefault(code, []).append(f"{cell} {target}".strip())


def build(ws, data, judged):
    """반환: ({셀: 조각을 만드는 함수(final)}, 변경 내역, 요약 수치, {항목코드: 자동화 상태와 까닭})"""
    L, rules, log = data["layout"], data["rules"], Log()
    col_of_rule = {r["official"]: col for col, r in rules.items() if r["kind"] in ("law", "admin")}
    ids = {}  # (종류, 결과 순번) → 인용 id. judge.py와 같은 순서로 매긴다
    for key, results in (("c", data["results"]), ("p", data["penalty_results"])):
        count = {}
        for n, r in enumerate(results):
            count[r["code"]] = count.get(r["code"], 0) + 1
            ids[(key, n)] = f"{key}{count[r['code']]}"

    expect = {}
    for key, results in (("c", data["results"]), ("p", data["penalty_results"])):
        for n, r in enumerate(results):
            expect.setdefault(r["code"], {})[ids[(key, n)]] = (r["cell"], r["label"])
    judged = dict(judged)
    facts = {it["code"]: {"no_judgment": "", "edit_fail": [], "fix_fail": [], "cell_fail": [], "moved": [], "lookup_fail": []}
             for it in data["items"]}
    # 법제처 조회가 안 된 조문 인용: 이런 것이 있는 항목은 AI 답이 있어도 '자동 반영'이 되면 안 된다
    for results in (data["results"], data["penalty_results"]):
        for r in results:
            if (r["verdict"] == V_ERR or r.get("cmp_failed")) and r["code"] in facts:
                facts[r["code"]]["lookup_fail"].append(f"{r['cell']} {r['label']}")
    for code in list(judged):
        got = {cid: (v["cell"], v["label"]) for cid, v in (judged[code].get("cite_info") or {}).items()}
        if got != expect.get(code, {}):
            del judged[code]
            why = "이 AI 판단은 지금 엑셀과 다른 내용으로 만든 것이라 쓰지 않았습니다. judge.py를 다시 돌리세요."
            log.add(code, "", "AI 판단", "", "", "(쓰지 않음)", "", why)
            if code in facts:
                facts[code]["no_judgment"] = why

    def ai_cite(code, cid):
        j = judged.get(code)
        if not j:
            return None
        c = next((c for c in j["answer"].get("citations", []) if c["id"] == cid), None)
        return dict(c, lines=(j.get("cite_lines") or {}).get(cid) or []) if c else None

    cell_plans, moves, skipped = {}, [], 0
    pen_cells, pen_before, pen_after = {}, {}, {}  # 처벌 수준 칸을 비울 때 대조할, 법별 처벌 조문 줄(원본 / 현행화한 뒤)
    for key, results in (("c", data["results"]), ("p", data["penalty_results"])):
        by_cell = {}
        for n, r in enumerate(results):
            by_cell.setdefault(r["cell"], []).append((ids[(key, n)], r))
        for cell, entries in by_cell.items():
            code = entries[0][1]["code"]
            segs = parse_cell(ws[cell].value or "", key == "p")
            blocks = [s for s in segs if "raw" not in s]
            if [(b["no"], b["branch"]) for b in blocks] != [(r["no"], r["branch"] or "") for _, r in entries]:
                skipped += 1
                log.add(code, cell, "근거 조문" if key == "c" else "처벌 조문", "", "", "(반영하지 못함)", "",
                        "이 칸의 조문 구성이 대조 결과와 맞지 않습니다. run.py를 이 엑셀로 다시 돌렸는지 확인하세요.")
                if code in facts:
                    facts[code]["cell_fail"].append(f"{cell}: 조문 구성이 대조 결과와 맞지 않음")
                continue
            plans, it = [], iter(entries)
            for s in segs:
                if "raw" in s:
                    plans.append({"lines": [[(l, K)] for l in s["raw"]], "tail": [], "dead": False, "sep": False})
                else:
                    cid, r = next(it)
                    c = ai_cite(r["code"], cid)
                    plans.append(plan_block(s, r, c, key == "p", col_of_rule, moves, log))
                    if (r["verdict"] in HARD_DEAD or r["verdict"] == V_REPLACED or (c or {}).get("type") in automation.MOVED_TYPES) \
                            and r["code"] in facts:
                        facts[r["code"]]["moved"].append(f"{cell} {r['label']}")
                    if key == "p":
                        sub = automation.law_sub(r["official"]) or automation.law_sub(r["rule"])
                        pen_before.setdefault((code, sub), []).extend([s["head"] + s["inline"]] + s["body"])
            cell_plans[cell] = plans
            if key == "p":
                pen_cells[cell] = code
    apply_moves(cell_plans, moves, log, lambda ref: str(ws[ref].value or ""))
    for cell, code in pen_cells.items():
        for p in cell_plans[cell]:
            if "key" in p and not p.get("dead"):
                lines = ["".join(t for t, k in ln if k != D) for ln in plan_lines(p)]
                pen_after.setdefault((code, automation.law_sub(p["key"][0])), []).extend(l for l in lines if l.strip())

    out = {cell: (lambda final, p=plans: render_lines(p, final)) for cell, plans in cell_plans.items()}

    # 법령 열 머리글의 시행일
    for col, law in L["law_cols"].items():
        rule = rules[col]
        ref = next((f"{col}{r}" for r in (L["header_row"], L["header_row"] + 1) if ws[f"{col}{r}"].value), None)
        if not ref:
            continue
        text = str(ws[ref].value)
        m = HDR_DATE.search(text)
        if rule["kind"] in ("law", "admin") and rule.get("ef") and m and rule["ef"] != law["date"]:
            ef = rule["ef"]
            new = f"('{ef[2:4]}. {ef[4:6]}. {ef[6:8]} 시행)"
            segs = [(text[:m.start()], K), (m.group(0), D), (new, A), (text[m.end():], K)]
            log.add("", ref, "머리글", law["name"], m.group(0), new, "법제처 현행 시행일", f"현행 이름: {rule['official']}")
        elif rule["kind"] == "none":
            new = "\n(현행 법제처 검색에 없음: 폐지 추정)"
            segs = [(text, K), (new, A)]
            log.add("", ref, "머리글", law["name"], "", new.strip(), "법제처 검색", "이 열의 조문은 모두 삭제 대상으로 표시했습니다.")
        else:
            continue
        out[ref] = (lambda final, s=segs: render_flat(s, final))

    # 점검항목·상세 설명·진단 기준, 처벌 수준 칸 (AI 판단이 있는 항목만)
    stats = {"edits_ok": 0, "edits_fail": 0, "fixes": 0, "fixes_fail": 0}
    for it in data["items"]:
        j = judged.get(it["code"])
        if not j:
            continue
        a = j["answer"]
        by_field = {}
        for e in a.get("edits") or []:
            by_field.setdefault(e["field"], []).append(e)
        for field, edits in by_field.items():
            ref = f"{L['item_cols'][FIELD_COL[field]]}{it['row']}"
            segs, rep = apply_edits(str(ws[ref].value or ""), edits)
            for e, ok, note in rep:
                stats["edits_ok" if ok else "edits_fail"] += 1
                if not ok:
                    facts[it["code"]]["edit_fail"].append(f"{ref}: {note}")
                before = e.get("old") or ("(추가)" + (f" - \"{e['after']}\" 다음" if e.get("after") else " - 맨 끝"))
                log.add(it["code"], ref, field, "", before, (e.get("new") or "(삭제)") if ok else "(반영하지 못함) " + (e.get("new") or ""),
                        BY_AI, note or a.get("reason", ""))
            if any(k != K for _, k in segs):
                out[ref] = (lambda final, s=segs: render_flat(s, final))
        levels = {p["셀"]: p for p in it.get("처벌수준") or []}
        evidence = j.get("fix_evidence")  # 값마다 AI가 짚은 근거 줄. 이 정보가 없는 옛 판단은 AI가 처벌 조문 칸에 실으려고 고른 줄로 대조한다
        picked = [l["text"] for cid, ls in (j.get("cite_lines") or {}).items() if cid.startswith("p") for l in ls]
        first = True
        for f in (a.get("penalty") or {}).get("fixes") or []:
            ref, new = f["cell"], f["value"].strip()
            if ref not in levels or norm(levels[ref]["값"]) == norm(new):
                continue
            old, kind, sub = levels[ref]["값"], levels[ref]["종류"], levels[ref]["법"]
            if new:
                rows = (evidence.get(ref) or []) if evidence is not None else None
                ok, why = automation.check_value(kind, new, [l["text"] for l in rows] if rows is not None else picked)
                if ok and rows:  # 값이 적힌 줄이 이 칸과 같은 법의 조문인지도 본다
                    ok, why = automation.check_law(sub, rows)
                proof = "근거 줄에서 값 확인: " + ", ".join(dict.fromkeys(f"{l['rule']} {l['label']}" for l in rows)) if rows else "근거 줄에서 값 확인"
            else:
                ok, why = automation.check_clear(kind, pen_before.get((it["code"], sub), []), pen_after.get((it["code"], sub), []))
                proof = f"처벌 조문 칸에서 {kind} 조항이 없어진 것 확인"
            if not ok:  # 근거를 확인하지 못한 값은 체크리스트에 써 넣지 않는다
                stats["fixes_fail"] += 1
                facts[it["code"]]["fix_fail"].append(f"{ref} → {new or '(비움)'}: {why}")
                log.add(it["code"], ref, "처벌 수준", "", old or "(비어 있음)", "(반영하지 못함) " + (new or "(비움)"), BY_AI, why)
                continue
            segs = ([(old, D)] if old else []) + ([("\n", D)] if old and new else []) + ([(new, A)] if new else [])
            out[ref] = (lambda final, s=segs: render_flat(s, final))
            stats["fixes"] += 1
            log.add(it["code"], ref, "처벌 수준", "", old or "(비어 있음)", new or "(비움)", f"{BY_AI} ({proof})",
                    a["penalty"].get("note", "") if first else "")
            first = False

    # 항목별 자동화 상태
    changed = {}
    for ref, make in out.items():
        if any(k != K for _, k in make(False)):
            changed.setdefault(int(re.search(r"\d+", ref).group(0)), []).append(re.match(r"[A-Z]+", ref).group(0))
    law_cols = set(L["law_cols"]) | ({L["pen_text_col"]} if L.get("pen_text_col") else set())
    level_cols = {p["col"] for p in L.get("pen_level_cols") or []}
    status = {}
    for it in data["items"]:
        cols = changed.get(it["row"], [])
        f = dict(facts[it["code"]], code_checks=log.checks.get(it["code"], []), changed=len(cols))
        state, why = automation.classify(judged.get(it["code"]), f)
        status[it["code"]] = {"row": it["row"], "status": state, "why": why,
                              "cite_cells": sum(1 for c in cols if c in law_cols), "level_cells": sum(1 for c in cols if c in level_cols),
                              "text_cells": sum(1 for c in cols if c not in law_cols and c not in level_cols)}
    stats.update(skipped=skipped, moves=len(moves), judged=len(judged))
    return out, log, stats, status


# ---------------------------------------------------------------- 엑셀에 쓰기 (바뀐 셀만)

def _col_no(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group(0):
        n = n * 26 + ord(ch) - 64
    return n


def sheet_path(zf, sheet_name):
    wb = etree.fromstring(zf.read("xl/workbook.xml"))
    rid = next(s.get(f"{{{RNS}}}id") for s in wb.iter(f"{{{NS}}}sheet") if s.get("name") == sheet_name)
    rels = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = next(r.get("Target") for r in rels if r.get("Id") == rid)
    return target.lstrip("/") if target.startswith("/") else "xl/" + target


def write_cells(root, cells, fonts):
    """cells: {셀: [(글, 종류)]}. 시트 XML에서 그 셀만 새 글로 바꾼다(서식 번호는 그대로)."""
    q = lambda tag: f"{{{NS}}}{tag}"  # noqa: E731
    rows = {r.get("r"): r for r in root.iter(q("row"))}
    for ref, segs in cells.items():
        row = rows.get(re.search(r"\d+", ref).group(0))
        if row is None:
            raise RuntimeError(f"{ref}: 시트에 이 행이 없습니다.")
        if row.get("customHeight") not in ("1", "true"):
            row.attrib.pop("ht", None)  # 사람이 정한 높이가 아니면 지운다(Excel이 열 때 내용에 맞춰 다시 잡는다)
        c = next((x for x in row if x.get("r") == ref), None)
        if c is None:  # 값도 서식도 없던 칸이면 새로 만든다(열 순서를 지켜 끼운다)
            c = etree.Element(q("c"), r=ref)
            later = [x for x in row if x.get("r") and _col_no(x.get("r")) > _col_no(ref)]
            if later:
                later[0].addprevious(c)
            else:
                row.append(c)
        for child in list(c):
            c.remove(child)
        segs = [(_BAD_XML.sub("", t).replace("\r", ""), k) for t, k in segs if t]
        if not segs:
            c.attrib.pop("t", None)
            continue
        c.set("t", "inlineStr")
        box = etree.SubElement(c, q("is"))
        if all(k == K for _, k in segs):
            t = etree.SubElement(box, q("t"))
            t.text = "".join(x for x, _ in segs)
            t.set(XML_SPACE, "preserve")
            continue
        name, size, bold, on_dark = fonts[ref]
        add_color, del_color = (LIGHT_BLUE, LIGHT_RED) if on_dark else (BLUE, RED)
        for text, kind in segs:
            r = etree.SubElement(box, q("r"))
            if kind != K:  # 그대로 두는 글은 서식을 적지 않는다(셀의 글꼴과 색을 그대로 따른다)
                pr = etree.SubElement(r, q("rPr"))
                if bold:
                    etree.SubElement(pr, q("b"))
                etree.SubElement(pr, q("sz"), val=f"{size:g}")
                etree.SubElement(pr, q("color"), rgb=add_color if kind == A else del_color)
                etree.SubElement(pr, q("rFont"), val=name)
                etree.SubElement(pr, q("charset"), val="129")
            t = etree.SubElement(r, q("t"))
            t.text = text
            t.set(XML_SPACE, "preserve")


def write_xlsx(src, dst, sheet_name, cells, fonts):
    # 원본을 먼저 다 읽은 뒤에 쓴다. 읽는 도중에 같은 파일을 쓰게 되어도 파일이 망가지지 않게 하려는 것이다
    with zipfile.ZipFile(io.BytesIO(Path(src).read_bytes())) as zin:
        target = sheet_path(zin, sheet_name)
        root = etree.fromstring(zin.read(target))
        write_cells(root, cells, fonts)
        xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                zout.writestr(info, xml if info.filename == target else zin.read(info.filename), compress_type=zipfile.ZIP_DEFLATED)


# ---------------------------------------------------------------- 실행

def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="대조 결과와 AI 판단을 체크리스트 엑셀에 써 넣는다(원본은 그대로 두고 새 파일을 만든다).")
    ap.add_argument("xlsx", help="원본 체크리스트 엑셀")
    ap.add_argument("result_json", help="run.py가 만든 현행화_결과_날짜.json")
    ap.add_argument("--judgments", default=None, help="judge.py가 만든 현행화_판단_날짜.json (생략하면 결과 파일 옆에서 찾는다)")
    ap.add_argument("--no-ai", action="store_true", help="AI 판단을 쓰지 않고 글자 대조 결과만 반영한다")
    ap.add_argument("--final", choices=["passed", "all"], default="passed",
                    help="반영본에서 색을 지워 확정할 범위. passed(기본): '자동 반영' 항목만. all: 모든 항목(사람이 검토를 마친 뒤에 쓴다)")
    args = ap.parse_args(argv)

    src, res_path = Path(args.xlsx), Path(args.result_json)
    for p in (src, res_path):
        if not p.is_file():
            sys.exit(f"파일을 찾지 못했습니다: {p}")
    data = json.loads(res_path.read_text(encoding="utf-8"))
    if "byl_texts" not in data:
        sys.exit("이 결과 파일은 옛 형식입니다. run.py를 다시 실행해 결과 파일을 새로 만드세요.")
    stamp = re.search(r"(\d{8})", res_path.stem)
    stamp = stamp.group(1) if stamp else "결과"
    L = data["layout"]
    import report

    out_dir = res_path.parent
    out_review = out_dir / f"현행화_체크리스트_검토용_{stamp}.xlsx"
    out_final = out_dir / f"현행화_체크리스트_{stamp}.xlsx"
    report.stop_if_same(src, out_review, out_final, out_dir / f"현행화_리포트_{stamp}.xlsx")
    report.stop_if_open(out_review, out_final, out_dir / f"현행화_리포트_{stamp}.xlsx")
    dup = duplicate_message(data["items"])
    if dup:
        sys.exit(dup)

    wb = openpyxl.load_workbook(src)
    if L["sheet"] not in wb.sheetnames:
        sys.exit(f"이 엑셀에 '{L['sheet']}' 시트가 없습니다. 결과 파일을 만든 엑셀이 맞는지 확인하세요.")
    expected_fingerprint = L.get("source_fingerprint")
    if expected_fingerprint:
        actual_fingerprint = sheet_fingerprint(wb, L["sheet"])
        if actual_fingerprint != expected_fingerprint:
            sys.exit("결과 파일을 만든 엑셀과 현재 엑셀의 대상 시트 내용이 다릅니다. 같은 엑셀로 run.py를 다시 실행하세요.")
    ws = wb[L["sheet"]]
    col = L["item_cols"]["점검항목"]
    diff = [it["code"] for it in data["items"] if str(ws[f"{col}{it['row']}"].value or "").strip() != it["점검항목"]]
    if diff:
        sys.exit(f"결과 파일과 엑셀의 점검항목이 {len(diff)}곳 다릅니다(예: {diff[0]}). 이 엑셀로 run.py를 다시 실행하세요.")

    judged, jpath, jnote = {}, None, ""
    if not args.no_ai:
        jpath = Path(args.judgments) if args.judgments else res_path.parent / f"현행화_판단_{stamp}.json"
        if jpath.is_file():
            try:
                jd = json.loads(jpath.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                jd = None
            if not isinstance(jd, dict):
                jnote = f"{jpath.name}의 형식이 올바르지 않아 쓰지 않았습니다. judge.py를 다시 실행하세요."
            else:
                try:
                    prompt_version = int(jd.get("prompt_version", 1))
                except (TypeError, ValueError):
                    prompt_version = 1
                if prompt_version < 3:
                    jnote = f"{jpath.name}은 옛 형식의 AI 답이라 쓰지 않았습니다. judge.py를 다시 돌리면 문구와 처벌 수준 칸까지 반영됩니다."
                elif jd.get("result_fingerprint") and jd["result_fingerprint"] != hashlib.sha256(res_path.read_bytes()).hexdigest():
                    jnote = f"{jpath.name}은 현재 대조 결과 JSON으로 만든 판단이 아니어서 쓰지 않았습니다. judge.py를 현재 결과로 다시 실행하세요."
                else:
                    judged = {j["code"]: j for j in jd.get("judgments") or []
                              if isinstance(j, dict) and j.get("code") and j.get("ok") and j.get("answer")}
        elif args.judgments:
            sys.exit(f"파일을 찾지 못했습니다: {jpath}")

    cells, log, stats, status = build(ws, data, judged)
    confirmed = {s["row"] for s in status.values() if args.final == "all" or s["status"] == AUTO}
    item_rows = {s["row"] for s in status.values()}
    fonts = {}
    review, final = {}, {}
    for ref, make in cells.items():
        r = make(False)
        if not any(k != K for _, k in r):
            continue  # 바뀐 것이 없는 칸은 건드리지 않는다
        row = int(re.search(r"\d+", ref).group(0))
        # 반영본: 확정하는 항목과 머리글은 색을 지우고, 나머지 항목은 검토용과 같은 색 표시를 남긴다
        review[ref], final[ref] = r, (make(True) if row in confirmed or row not in item_rows else r)
        font = ws[ref].font
        color = font.color
        white = color is not None and ((color.type == "theme" and color.theme == 0 and not color.tint)
                                       or (color.type == "rgb" and str(color.rgb).upper().endswith("FFFFFF")))
        fonts[ref] = (font.name or "맑은 고딕", float(font.sz or 11), bool(font.b), white)

    write_xlsx(src, out_review, L["sheet"], review, fonts)
    write_xlsx(src, out_final, L["sheet"], final, fonts)

    n_items, n_ai = len(data["items"]), stats["judged"]
    counts = {name: sum(1 for s in status.values() if s["status"] == name) for name in automation.STATUSES}
    notes = ["검토용 파일에서 파란 글자는 추가·수정한 곳, 빨간 글자는 삭제 대상입니다. "
             + ("반영본은 모든 항목에서 빨간 글자를 지우고 파란 글자를 보통 글자로 바꾼 것입니다(--final all)." if args.final == "all" else
                "반영본은 '자동 반영' 항목만 빨간 글자를 지우고 파란 글자를 보통 글자로 바꿔 확정한 것이고, "
                "나머지 항목에는 검토용과 같은 색 표시가 남아 있습니다('자동화 결과' 시트 참고)."),
             f"AI 판단을 반영한 항목: {n_ai}/{n_items}개. AI 판단이 없는 항목은 근거 조문 칸과 처벌 조문 칸만 글자 대조 결과로 고쳤고, "
             "점검항목·상세 설명·진단 기준·처벌 수준 칸은 그대로입니다." if n_ai < n_items else
             f"AI 판단을 반영한 항목: {n_ai}/{n_items}개."]
    if jnote:
        notes.append(jnote)
    # --final all은 검토가 끝났다고 보고 모두 확정한다. 검토가 필요하거나 판단하지 못한 항목이 섞여 있으면 알린다
    final_warn = ""
    if args.final == "all" and counts[automation.AUTO] < n_items:
        final_warn = (f"※ --final all: 검토 필요 {counts[automation.REVIEW]}개, 판단 불가 {counts[automation.UNRESOLVED]}개 항목도 "
                      "확인 없이 확정했습니다. 이 항목들의 빨간 글자(삭제 대상)는 반영본에서 지워졌습니다. "
                      "사람이 검토용 파일로 검토를 마친 경우에만 이 반영본을 쓰세요.")
        notes.insert(0, final_warn)
    # 법제처 조회에 실패한 것이 있으면 결과가 덜 된 것임을 맨 앞에 적는다
    n_fail = int(data.get("lookup_failed") or 0)
    n_err = sum(1 for r in list(data.get("results") or []) + list(data.get("penalty_results") or []) if r.get("verdict") == V_ERR)
    warn = ""
    if n_fail or n_err:
        warn = ("※ 법제처 조회 실패: " + ", ".join(x for x in (f"실패한 조회 {n_fail}건" if n_fail else "",
                                                          f"확인하지 못한 조문 인용 {n_err}건" if n_err else "") if x)
                + ". 이 결과는 현행화가 덜 된 것입니다. 잠시 뒤 다시 실행하세요(실패한 것만 다시 조회합니다).")
        notes.insert(0, warn)
    rows = []
    for it in data["items"]:
        s, a = status[it["code"]], (judged.get(it["code"]) or {}).get("answer") or {}
        blocking, memo = automation.checks_of(a)
        rows.append([it["code"], s["row"], s["status"], ["• " + w for w in s["why"]], a.get("verdict", "(AI 판단 없음)"),
                     s["cite_cells"], s["text_cells"], s["level_cells"], ["• " + x for x in blocking], ["• " + x for x in memo]])
    xlsx = out_dir / f"현행화_리포트_{stamp}.xlsx"
    # 반영본에 색 표시가 남았는지는 --final all 여부에 따라 다르므로 안내도 그에 맞춘다
    if args.final == "all":
        left_review = "--final all로 만들어, 반영본에서는 이 항목도 색을 지우고 확정했습니다. 색 표시는 검토용 파일에 있습니다."
        left_unres = "나머지 제안은 --final all로 만들어 반영본에서 색을 지우고 확정했습니다. 색 표시는 검토용 파일에 있습니다."
    else:
        left_review, left_unres = "반영본에도 색 표시를 남겼습니다.", "나머지 제안은 색 표시로 남겼습니다."
    report.add_changes(xlsx, log, notes, status=rows, status_notes=[w for w in (warn, final_warn) if w] + [
        f"자동 반영 {counts[automation.AUTO]}개 / 검토 필요 {counts[automation.REVIEW]}개 / 판단 불가 {counts[automation.UNRESOLVED]}개. "
        "상태는 실행을 멈추는 장치가 아니라, 어디부터 확인할지 알려 주는 표시입니다.",
        "자동 반영: 코드 검증을 모두 통과한 항목입니다. 반영본에서 색을 지우고 확정했습니다.",
        "검토 필요: 제안은 만들었지만 사람이 정할 것이 남은 항목입니다. " + left_review,
        "판단 불가: AI 판단이 없거나 코드 검증에 걸린 항목입니다. 검증에 걸린 수정은 써 넣지 않았고, " + left_unres])

    by_col = {}
    for ref in review:
        by_col[re.match(r"[A-Z]+", ref).group(0)] = by_col.get(re.match(r"[A-Z]+", ref).group(0), 0) + 1
    print(f"고친 칸 {len(review)}개: " + ", ".join(f"{c}열 {n}" for c, n in sorted(by_col.items(), key=lambda x: _col_no(x[0]))))
    print(f"AI 판단을 반영한 항목 {n_ai}/{n_items}개"
          + (f", 문구 수정 {stats['edits_ok']}곳 반영 / {stats['edits_fail']}곳 반영 못 함, "
             f"처벌 수준 칸 {stats['fixes']}곳 반영 / {stats['fixes_fail']}곳은 근거를 확인하지 못해 넣지 않음" if n_ai else ""))
    print("자동화 상태: " + ", ".join(f"{name} {n}개" for name, n in counts.items()))
    if stats["skipped"]:
        print(f"조문 구성이 맞지 않아 건너뛴 칸 {stats['skipped']}개 (변경 내역 시트 참고)")
    if jnote:
        print(jnote)
    print(f"검토용(모든 제안을 색으로 표시): {out_review}")
    if args.final == "all":
        print(f"반영본(모든 항목 확정, 색 없음): {out_final}")
        if final_warn:
            print(final_warn)
    elif counts[automation.AUTO] == n_items:
        print(f"반영본(모든 항목이 자동 반영, 색 없음): {out_final}")
    else:
        print(f"반영본('자동 반영' {counts[automation.AUTO]}개 항목만 확정, 나머지 {n_items - counts[automation.AUTO]}개는 색 표시 유지): {out_final}")
        print("  사람이 검토를 마친 뒤 모두 확정한 파일이 필요하면 같은 명령 끝에 --final all 을 붙여 apply.py를 다시 실행하세요.")
    print(f"항목별 상태와 까닭: {xlsx} 의 '자동화 결과' 시트")
    print(f"변경 내역 {len(log)}건: {xlsx} 의 '체크리스트 변경 내역' 시트")
    if warn:
        print(warn)
    return 0


if __name__ == "__main__":
    sys.exit(main())
