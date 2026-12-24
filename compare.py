"""2~3단계: 근거 조문의 현행 원문을 받아 체크리스트 발췌와 대조하고 판정한다.

- 법률·시행령: 현행 조문 + 법제처 신구 대비(체크리스트 기준일 → 오늘)를 함께 본다.
  인용한 문장이 그대로여도 같은 조에 항이 새로 생겼으면 잡아낸다.
- 고시(행정규칙): 과거 원문을 조회할 수 없어, 체크리스트 발췌와 현행 조문을 줄 단위로만 대조한다.
"""
import difflib
import re
from pathlib import Path

from extract import cited_hang, label_of

V_SAME = "그대로"
V_OTHER = "같은 조에 다른 변경"
V_CHANGED = "문장 바뀜"
V_REPLACED = "번호는 같고 내용이 다름"
V_NOART = "조문 없음"
V_DEL = "조문 삭제"
V_NORULE = "규정 없음"
V_ERR = "조회 실패"
BYL_SAME = "별표 일치"
BYL_DIFF = "별표와 다름"
BYL_NOFILE = "별표 대조 못 함"
SEVERITY = [V_SAME, V_OTHER, V_CHANGED, V_REPLACED, V_NOART, V_DEL, V_NORULE, V_ERR]  # 뒤로 갈수록 무겁다

_TAG1 = re.compile(r"<[^<>]*\d{4}\s*\.[^<>]*>")       # <개정 2023.3.14>
_TAG2 = re.compile(r"\[[^\[\]]*\d{4}\s*\.[^\[\]]*\]")  # [본조신설 2020.2.4]
_DOTS = str.maketrans({c: "ㆍ" for c in "·・･‧∙•⋅"})
_QUOTES = str.maketrans({c: "" for c in "\"'“”‘’„‟"})
_ART_LABEL = re.compile(r"^(제\d+조(?:의\d+)?)(?:\((.*)\))?")
_ART_HEAD = re.compile(r"^제\d+조(?:의\d+)?\s*\([^)]*\)\s*")


def norm(s):
    """개정 표시·띄어쓰기·가운뎃점·따옴표 모양 차이를 없앤 비교용 문자열."""
    s = _TAG2.sub("", _TAG1.sub("", s or ""))
    s = s.translate(_DOTS).translate(_QUOTES).replace("\u00a0", " ").replace("－", "-").replace("–", "-")
    return re.sub(r"\s+", "", s)


def sim(a, b):
    return difflib.SequenceMatcher(None, norm(a), norm(b), autojunk=False).ratio()


def flatten(node):
    """법령 조문 JSON(본문·항·호·목)에서 문장을 순서대로 꺼낸다."""
    out = []
    if isinstance(node, list):
        for x in node:
            out += flatten(x)
    elif isinstance(node, dict):
        for k in ("본문", "내용"):
            if isinstance(node.get(k), str) and node[k].strip():
                out.append(node[k].strip())
        for k in ("항", "호", "목"):
            if k in node:
                out += flatten(node[k])
    return out


def split_units(text):
    """항·호·목 구분 없이 한 덩어리로 온 고시 조문을 문장 단위로 쪼갠다(대응 문장 찾기용)."""
    # 호 표시("1. ")는 앞 글자에 바로 붙어 나온다("…한다.1. 5만명"). 날짜("2026. 7. 1.")는 앞에 빈칸이 있어 걸리지 않는다.
    parts = re.split(r"(?=[①-⑳])|(?<=[^\d\s])(?=\d{1,2}\.(?:\s|[가-힣「(\"“]))|(?<=[^가-힣])(?=[가-하]\.\s)", text or "")
    return [p.strip() for p in parts if p and p.strip()]


def clean_unit(u):
    """체크리스트에 옮겨 적을 문장: 끝에 붙은 <개정 …>, [본조신설 …] 표시를 뗀다."""
    return re.sub(r"[ \t]+", " ", _TAG2.sub("", _TAG1.sub("", u or ""))).strip()


def units_of(text, kind):
    """현행 조문 전문을 줄(항·호·목) 단위로 나눈다. 맨 앞의 조문 제목("제N조(제목)")은 뗀다.

    법령은 서버가 이미 줄로 나눠 준다. 고시는 한 덩어리로 오므로 ①, 1., 가. 표시를 보고 쪼갠다.
    """
    lines = [l.strip() for l in (text or "").split("\n") if l.strip()]
    if kind == "admin":
        lines = [u for l in lines for u in split_units(l)]
    if lines:
        lines[0] = _ART_HEAD.sub("", lines[0]).strip()
    return [u for u in (clean_unit(l) for l in lines) if u]


def no_str(c):
    return f"{c['no']}의{c['branch']}" if c["branch"] else str(c["no"])


def _squash(s):
    return re.sub(r"[\sㆍ·]", "", s or "")


def _d(x):
    """묶음(dict)이 올 자리에 다른 것이 오면 빈 묶음으로 본다. 서버가 "확인 불가" 같은 글자로 답할 때가 있다."""
    return x if isinstance(x, dict) else {}


# ---------------------------------------------------------------- 규정(법령·고시) 확인

def resolve_rule(api, col, name, date):
    """머리글의 규정 이름이 법령인지 고시인지 가리고, 현행 이름·시행일·조문 목차를 받는다."""
    rule = {"col": col, "name": name, "date": date, "kind": "error", "official": name, "ef": "", "toc": [],
            "amend_count": None, "new_articles": [], "byl_files": {}, "law_type": "", "penalty_articles": [], "note": ""}
    r = api.call("get_law_info", {"law_name": name})
    if r["ok"]:
        d = r["data"] or {}
        rule.update(kind="law", official=d.get("법령명") or name, ef=(d.get("현행_시행본") or {}).get("시행일자", ""),
                    law_type=d.get("법종구분", ""))
        off = 0
        while True:
            t = api.call("get_article_list", {"law_name": rule["official"], "offset": off, "limit": 100})
            items = ((t["data"] or {}).get("조문목록") or []) if t["ok"] else []
            rule["toc"] += [(i.get("조문", ""), i.get("제목", "")) for i in items if i.get("제목")]
            rule["ef"] = rule["ef"] or ((t["data"] or {}).get("시행일자", "") if t["ok"] else "")
            if len(items) < 100:
                break
            off += 100
        if date:
            c = api.call("compare_law_versions", {"law_name": rule["official"], "from_date": date}, timeout=180)
            if c["ok"]:
                d = _d(c["data"])
                rule["amend_count"] = d.get("사이에_시행된_개정_수")
                if d.get("대비") and not isinstance(d["대비"], dict):
                    rule["note"] = "기준일 이후 신구 대비를 받지 못했습니다."
                cmp_ = _d(d.get("대비"))
                names = [x.get("조문", "") for x in cmp_.get("변경조문") or [] if isinstance(x, dict) and x.get("구분") == "신설"]
                names += [s[:-3].strip() for s in _d(cmp_.get("생략")).get("조문") or [] if isinstance(s, str) and s.endswith(" 신설")]
                for n in names:
                    m = _ART_LABEL.match(n)
                    if m:
                        rule["new_articles"].append((m.group(1), m.group(2) or ""))
            else:
                rule["note"] = "기준일 이후 신구 대비를 받지 못했습니다."
        return rule
    if not r["not_found"]:
        rule["note"] = r["error"] or ""
        return rule

    a = api.call("get_admin_rule", {"query": name})
    if a["ok"]:
        d = a["data"] or {}
        info = d.get("규정") or {}
        rule.update(kind="admin", official=info.get("이름") or name, ef=info.get("시행일자", ""))
        if (d.get("선택") or {}).get("후보_수", 1) > 1:
            rule["note"] = "같은 이름 후보가 여러 개라 서버가 하나를 골랐습니다. 맞는 규정인지 확인이 필요합니다."
        rule["toc"] = [(x["조"], x.get("제목", "")) for x in d.get("조문") or [] if x.get("조")]
        for b in d.get("별표") or []:
            m = re.match(r"별표\s*(\d+(?:의\d+)?)$", (b.get("번호") or "").strip())
            if m and b.get("파일"):
                rule["byl_files"][m.group(1)] = b["파일"]
        for lab in (d.get("생략") or {}).get("조문") or []:  # 길어서 빠진 조문은 하나씩 받아 제목을 채운다
            if re.fullmatch(r"제\d+조(의\d+)?", lab):
                one = api.call("get_admin_rule", {"query": rule["official"], "no": lab[1:].replace("조", "")})
                arts = ((one["data"] or {}).get("조문") or []) if one["ok"] else []
                if arts:
                    rule["toc"].append((lab, arts[0].get("제목", "")))
    elif a["not_found"]:
        rule["kind"] = "none"
        rule["note"] = "현행 법령·행정규칙 검색에서 찾지 못했습니다(폐지 추정)."
    else:
        rule["note"] = a["error"] or ""
    return rule


# ---------------------------------------------------------------- 조문 받기

def fetch_article(api, rule, c):
    """현행 조문과(법령이면) 기준일 원문·신구 대비를 받는다."""
    art = {"status": "error", "title": "", "units": [], "text": "", "source": "", "old_text": None,
           "changes": [], "renumbered": [], "error": ""}
    if rule["kind"] == "law":
        args = {"law_name": rule["official"], "no": c["no"]}
        if c["branch"]:
            args["branch"] = c["branch"]
        r = api.call("get_article", args)
        if r["ok"] and (r["data"] or {}).get("결과") == "없음":  # 서버가 "그 번호의 조문이 없다"고 답한 경우
            art["status"] = "missing"
        elif r["ok"]:
            d = r["data"] or {}
            units = flatten({"본문": d.get("본문"), "항": d.get("항", [])})
            deleted = bool(d.get("삭제")) or bool(units and re.match(r"^제\d+조(의\d+)?\s*삭제", units[0]))
            text = "\n".join(units)
            if units and not deleted:
                units = [u for u in [_ART_HEAD.sub("", units[0])] + units[1:] if u]
            art.update(status="deleted" if deleted else "ok", title=d.get("제목", ""), units=units,
                       text=text, source=d.get("출처", ""))
        else:
            art.update(status="missing" if r["not_found"] else "error", error=r["error"] or "")
        if rule["date"] and art["status"] != "error":
            c2 = api.call("compare_law_versions", {"law_name": rule["official"], "from_date": rule["date"], "no": no_str(c)}, timeout=180)
            if c2["ok"]:
                d = _d(c2["data"])
                art["old_text"] = _d(d.get("조문_전문")).get("시작_시점")
                if d.get("대비") and not isinstance(d["대비"], dict):
                    art["cmp_failed"] = True
                ch = _d(d.get("대비")).get("변경조문") or []
                if ch and isinstance(ch[0], dict):
                    art["changes"] = ch[0].get("바뀐_부분") or []
                    art["renumbered"] = ch[0].get("번호만_바뀐_곳") or []
            elif not c2["not_found"]:
                art["cmp_failed"] = True
    elif rule["kind"] == "admin":
        r = api.call("get_admin_rule", {"query": rule["official"], "no": no_str(c)})
        arts = ((r["data"] or {}).get("조문") or []) if r["ok"] else []
        if arts:
            text = arts[0].get("내용", "")
            deleted = bool(re.match(r"^제\d+조(의\d+)?\s*삭제", text))
            art.update(status="deleted" if deleted else "ok", title=arts[0].get("제목", ""), units=split_units(text),
                       text=text, source=(r["data"] or {}).get("출처", ""))
        elif r["ok"] or r["not_found"]:
            art["status"] = "missing"
        else:
            art["error"] = r["error"] or ""
    return art


def fetch_by_label(api, rule, label):
    """'제64조의2' 같은 조문 번호로 현행 조문을 받는다(신구 대비 없이)."""
    m = re.fullmatch(r"제(\d+)조(?:의(\d+))?", label or "")
    if not m:
        return None
    return fetch_article(api, dict(rule, date=None), {"no": int(m.group(1)), "branch": m.group(2) or ""})


def fetch_penalty_articles(api, rule):
    """법률의 현행 처벌 조문(제목에 벌칙·과징금·과태료가 들어간 조문) 전문을 모은다."""
    out = []
    for lab, title in rule["toc"]:
        if re.search(r"벌칙|과징금|과태료", title or ""):
            art = fetch_by_label(api, rule, lab)
            if art and art["status"] == "ok":
                out.append({"label": lab, "title": art["title"], "text": art["text"]})
    return out


def is_act(rule):
    """법률인가(시행령·시행규칙이 아닌가). 처벌 조문은 법률에만 있다."""
    return rule["kind"] == "law" and (rule["law_type"] == "법률" or (not rule["law_type"] and "시행" not in rule["name"]))


def match_law_tag(tag, rules):
    """처벌 조문 칸의 '[신용정보보호법]' 같은 이름표를 법령 열의 법률과 잇는다(앞 글자가 가장 길게 겹치는 것)."""
    def prefix(a, b):
        n = 0
        for x, y in zip(a, b):
            if x != y:
                break
            n += 1
        return n

    cands = [r for r in rules.values() if is_act(r)]
    wanted = _squash(tag)
    exact = [r for r in cands if wanted in {_squash(r["name"]), _squash(r["official"])}]
    if len(exact) == 1:
        return exact[0]
    scored = [(max(prefix(_squash(tag), _squash(r["name"])), prefix(_squash(tag), _squash(r["official"]))), r) for r in cands]
    best = max(scored, key=lambda x: x[0], default=(0, None))
    return best[1] if best[0] >= 2 else None


# ---------------------------------------------------------------- 판정

def find_move(title, toc, exclude=None):
    """옛 제목과 가장 비슷한 현행 조문을 찾는다. 0.6 미만이면 후보로 치지 않는다."""
    best = max(((sim(title, t), lab, t) for lab, t in toc if t and lab != exclude), default=None)
    if not best or best[0] < 0.6:
        return None
    return {"label": best[1], "title": best[2], "score": round(best[0], 2), "strong": best[0] >= 0.85}


def _fmt_part(p):
    old, new = (p.get("구") or "").strip(), (p.get("신") or "").strip()
    body = f"{old} → {new}" if old and new else (new or old)
    return f"[{p.get('구분', '')}] {p.get('위치', '')}: {body}"


def judge(c, rule, art, toc_for_move):
    """인용 하나를 판정한다. 반환값은 리포트와 다음 단계(LLM 판단)가 그대로 쓴다."""
    res = dict(c)
    res.update({"label": label_of(c), "kind": rule["kind"], "official": rule["official"], "cur_ef": rule["ef"],
                "cur_title": art["title"], "cur_text": art["text"], "source": art["source"], "pairs": [],
                "cited_changes": [], "other_changes": [], "new_parts": [], "renumbered": art["renumbered"],
                "move": None, "baseline_miss": [], "title_changed": False, "explain": ""})
    lines = [l for l in c["lines"] if norm(l)]

    if rule["kind"] == "none":
        res["verdict"], res["explain"] = V_NORULE, "현행 법제처 검색에서 이 규정을 찾지 못했습니다(폐지 추정)."
    elif rule["kind"] == "error" or art["status"] == "error":
        res["verdict"], res["explain"] = V_ERR, f"법제처 조회에 실패했습니다: {(art['error'] or rule['note'])[:120]}"
    elif art["status"] == "missing":
        res["verdict"], res["explain"] = V_NOART, "현행 규정에 이 번호의 조문이 없습니다."
    elif art["status"] == "deleted":
        res["verdict"], res["explain"] = V_DEL, "이 조문은 삭제되었습니다."
    else:
        cur_n = norm(art["text"])
        missing = [l for l in lines if norm(l) not in cur_n]
        found = 1 - len(missing) / len(lines) if lines else 0.0
        tsim = sim(c["title"], art["title"])
        res["title_changed"] = norm(c["title"]) != norm(art["title"])
        if tsim < 0.6 and found < 0.3:
            res["verdict"] = V_REPLACED
            res["explain"] = f"같은 번호의 현행 조문은 '{art['title']}'(으)로, 체크리스트가 인용한 내용과 다릅니다."
        elif missing:
            res["verdict"] = V_CHANGED
            res["explain"] = f"인용한 {len(lines)}줄 가운데 {len(missing)}줄이 현행 조문과 다릅니다."
            for l in missing:
                best = max(((sim(l, u), u) for u in art["units"]), default=(0.0, ""))
                res["pairs"].append({"old": l, "new": best[1] if best[0] >= 0.5 else "", "score": round(best[0], 2)})
        elif art["changes"]:
            res["verdict"] = V_OTHER
        else:
            res["verdict"], res["explain"] = V_SAME, "인용한 문장이 현행 조문에 그대로 있습니다."
        if res["title_changed"] and res["verdict"] != V_REPLACED:
            res["explain"] += f" 조문 제목이 '{art['title']}'(으)로 바뀌었습니다."
        if art.get("cmp_failed"):
            res["cmp_failed"] = True  # 실패했을 때만 적는다(정상 실행의 결과 파일은 전과 똑같다). 엑셀 반영 단계가 이 항목을 '판단 불가'로 둔다
            res["explain"] += " 법제처 신구 대비를 받지 못해, 같은 조의 다른 변경은 확인하지 못했습니다. 다시 실행해 확인하세요."

    # 법제처 신구 대비: 인용한 항에 걸린 변경과 그 밖의 변경을 나눈다
    hang = cited_hang(c["lines"])
    for p in art["changes"]:
        m = re.match(r"제(\d+)항", p.get("위치", ""))
        touches = (not hang) or bool(m and int(m.group(1)) in hang)
        if p.get("구분") == "신설":
            res["new_parts"].append(_fmt_part(p))
        elif touches:
            res["cited_changes"].append(_fmt_part(p))
        else:
            res["other_changes"].append(_fmt_part(p))
    if res.get("verdict") == V_OTHER:
        n_new, n_etc = len(res["new_parts"]), len(res["cited_changes"]) + len(res["other_changes"])
        res["explain"] = f"인용한 문장은 그대로지만 같은 조의 다른 부분이 바뀌었습니다(새로 생긴 항·호 {n_new}곳, 그 밖의 변경 {n_etc}곳)."
    if res.get("verdict") == V_CHANGED and rule["kind"] == "law" and art["old_text"] is not None and not art["changes"]:
        res["explain"] += " 법제처 신구 대비에는 이 조문의 변경이 없어, 체크리스트 원문의 오타나 옛 판본일 수 있습니다."

    if res["verdict"] in (V_DEL, V_REPLACED, V_NOART, V_NORULE):
        res["move"] = find_move(c["title"], toc_for_move, exclude=res["label"] if rule["kind"] != "none" else None)

    if art["old_text"]:  # 체크리스트에 적힌 문장이 기준일 당시 공식 원문과 같은가
        old_n = norm(art["old_text"])
        res["baseline_miss"] = [l for l in lines if norm(l) not in old_n]
    return res


# ---------------------------------------------------------------- 별표

def _read_text(path):
    for enc in ("utf-8-sig", "cp949"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return ""


def find_byl_files(official, byl_no, byl_dir):
    """'[별표 3] …(규정 이름).txt' 꼴의 별표 원문 파일을 찾는다."""
    files = []
    if byl_dir and Path(byl_dir).is_dir():
        want = _squash(official)
        for f in sorted(Path(byl_dir).glob("*.txt")):
            m = re.match(r"^\[별표\s*([\d\s의]+)\]", f.name)
            file_no = re.sub(r"\s+", "", m.group(1)) if m else ""
            if m and file_no == byl_no and want in _squash(f.name):
                files.append(f)
    return files


def fetch_common_refs(api, rules, settings, log=print):
    """설정 파일의 '공통_참고_조문'(여러 항목에 공통으로 필요한 조문)을 현행 원문으로 받는다."""
    out, extra = [], {}
    for e in settings.get("공통_참고_조문") or []:
        name, label = e.get("규정", ""), e.get("조문", "")
        rule = next((r for r in rules.values() if _squash(name) in (_squash(r["official"]), _squash(r["name"]))), None)
        if rule is None:
            rule = extra.get(name) or extra.setdefault(name, resolve_rule(api, "", name, None))
        art = fetch_by_label(api, rule, label) if rule["kind"] in ("law", "admin") else None
        if art and art["status"] == "ok":
            out.append({"rule": rule["official"], "kind": rule["kind"], "label": label, "title": art["title"], "text": art["text"],
                        "memo": e.get("메모", "")})
        else:
            log(f"  공통 참고 조문을 받지 못함: {name} {label}")
    return out


def check_byl(res, byl_dir, link=""):
    """셀에 붙여 넣은 별표 내용을 별표 원문 파일(txt)과 대조한다. 서버가 고시 별표 본문을 주지 않기 때문이다."""
    if not res["byl_lines"]:
        return None
    files = find_byl_files(res["official"], res["byl_no"], byl_dir)
    body = [l for l in res["byl_lines"][1:] if norm(l)]  # 첫 줄은 "[별표 3] 제목"
    if not files:
        where = f" 법제처 파일: {link}" if link else ""
        return {"status": BYL_NOFILE, "detail": f"별표 {res['byl_no']} 원문 파일(txt)을 주지 않아 대조하지 못했습니다.{where}", "pairs": []}
    text = _read_text(files[0])
    text_n = norm(text)
    file_lines = [l.strip() for l in text.split("\n") if norm(l)]
    pairs = []
    for l in body:
        if norm(l) in text_n:
            continue
        best = max(((sim(l, fl), fl) for fl in file_lines), default=(0.0, ""))
        pairs.append({"old": l, "new": best[1] if best[0] >= 0.5 else "", "score": round(best[0], 2)})
    if not pairs:
        return {"status": BYL_SAME, "detail": f"{files[0].name}와 {len(body)}줄 모두 일치합니다.", "pairs": []}
    return {"status": BYL_DIFF, "detail": f"{files[0].name}와 {len(body)}줄 중 {len(pairs)}줄이 다릅니다(개정 또는 체크리스트 오타).", "pairs": pairs}


# ---------------------------------------------------------------- 전체 실행

def analyze(api, layout, cites, settings, byl_dir=None, pen_cites=(), log=print):
    rules = {}
    for col, law in layout["law_cols"].items():
        log(f"  규정 확인: {col}열 {law['name']}")
        rules[col] = resolve_rule(api, col, law["name"], law["date"])

    # 폐지된 규정의 옛 조문이 어디로 갔는지 찾을 때 쓸 후속 규정(설정 파일에 사람이 적어 둔 값)
    successor_names = {_squash(k): v for k, v in (settings.get("후속_규정") or {}).items()}
    extra_rules = {}

    def move_rule(rule):
        """옮겨 간 곳을 찾아볼 규정: 살아 있는 규정은 자기 자신, 폐지된 규정은 설정에 적힌 후속 규정."""
        if rule["kind"] != "none":
            return rule, False
        target = successor_names.get(_squash(rule["name"]))
        if not target:
            return None, False
        for r in list(rules.values()) + list(extra_rules.values()):
            if r["kind"] in ("law", "admin") and _squash(target) in (_squash(r["name"]), _squash(r["official"])):
                return r, True
        extra_rules[target] = resolve_rule(api, "", target, None)
        return extra_rules[target], True

    arts, move_texts = {}, {}

    def run_one(c, rule):
        key = (rule["col"], rule["official"], c["no"], c["branch"])
        if key not in arts:
            arts[key] = fetch_article(api, rule, c)
        target, from_setting = move_rule(rule)
        res = judge(c, rule, arts[key], target["toc"] if target else [])
        if res["move"]:
            mv = res["move"]
            mv.update(rule=target["official"], from_setting=from_setting, kind=target["kind"])
            tkey = (target["official"], mv["label"])
            if tkey not in move_texts:  # 후보 조문의 현행 전문(다음 단계에서 대체 근거로 쓸 수 있는지 판단할 자료)
                art = fetch_by_label(api, target, mv["label"])
                move_texts[tkey] = art["text"] if art and art["status"] == "ok" else ""
            mv["text"] = move_texts[tkey]
        return res

    log(f"  조문 조회: {len({(c['col'], c['no'], c['branch']) for c in cites})}개")
    results = []
    for c in cites:
        rule = rules[c["col"]]
        res = run_one(c, rule)
        res["byl"] = check_byl(res, byl_dir, link=rule.get("byl_files", {}).get(res["byl_no"], ""))
        results.append(res)

    # 처벌 조문 칸: 이름표로 법률을 찾아 같은 방식으로 대조한다
    pen_results = []
    if pen_cites:
        log(f"  처벌 조문 대조: {len(pen_cites)}건")
    for c in pen_cites:
        rule = match_law_tag(c["tag"], rules)
        c = dict(c)
        if rule is None:
            unknown = {"col": c["col"], "name": c["tag"], "date": None, "kind": "error", "official": c["tag"], "ef": "", "toc": [],
                       "note": "처벌 조문의 법령 이름표를 법령 열과 잇지 못했습니다."}
            res = judge(c, unknown, {"status": "error", "title": "", "units": [], "text": "", "source": "", "old_text": None,
                                     "changes": [], "renumbered": [], "error": unknown["note"]}, [])
        else:
            c.update(rule=rule["name"], date=rule["date"])
            res = run_one(c, rule)
        res["byl"] = None
        pen_results.append(res)
    for rule in rules.values():
        if pen_cites and is_act(rule):
            rule["penalty_articles"] = fetch_penalty_articles(api, rule)

    # 폐지된 규정의 후속 규정 전문(다음 단계에서 대체 근거를 고를 자료)
    successors = {}
    for rule in rules.values():
        if rule["kind"] == "none":
            target, _ = move_rule(rule)
            if target and target["kind"] in ("law", "admin"):
                articles = []
                for lab, title in target["toc"]:
                    art = fetch_by_label(api, target, lab)
                    if art and art["status"] == "ok":
                        articles.append({"label": lab, "title": art["title"] or title, "text": art["text"]})
                successors[rule["name"]] = {"rule": target["official"], "ef": target["ef"], "kind": target["kind"], "articles": articles}

    # 체크리스트가 인용하지 않은 조문
    #  - 법령: 기준일 이후 새로 생긴 조문(신구 대비로 확인됨) → 점검항목 추가 검토 후보
    #  - 고시: 과거 원문이 없어 신설 여부를 가릴 수 없으므로, 현행 조문 가운데 인용되지 않은 것을 참고용으로만 낸다
    cited_now = {(r["official"], r["label"]) for r in results if r["verdict"] in (V_SAME, V_OTHER, V_CHANGED)}
    moves = {}
    for r in results:
        if r["move"]:
            moves.setdefault((r["move"]["rule"], r["move"]["label"]), set()).add((r["col"], r["label"], r["move"]["strong"]))
    new_articles, uncited_admin = [], []
    for col, rule in rules.items():
        if rule["kind"] == "law":
            for lab, title in rule["new_articles"]:
                new_articles.append({"col": col, "rule": rule["official"], "label": lab, "title": title})
        elif rule["kind"] == "admin":
            for lab, title in rule["toc"]:
                if (rule["official"], lab) in cited_now:
                    continue
                src = moves.get((rule["official"], lab), set())
                if any(strong for _, _, strong in src):  # 옛 번호로 이미 인용하고 있는 조문
                    continue
                note = ", ".join(f"{c}열 {l}이(가) 옮겨 간 곳 후보" for c, l, _ in sorted(src))
                uncited_admin.append({"col": col, "rule": rule["official"], "label": lab, "title": title, "note": note})
    # 다음 단계(AI 판단)에 통째로 넘길 자료: 설정 파일에 적어 둔 공통 참고 조문, 체크리스트가 인용한 별표의 원문
    common_refs = fetch_common_refs(api, rules, settings, log)
    byl_texts = []
    for official, byl_no in sorted({(r["official"], r["byl_no"]) for r in results if r["byl_lines"]}):
        files = find_byl_files(official, byl_no, byl_dir)
        if files:
            byl_texts.append({"rule": official, "no": byl_no, "file": files[0].name, "text": _read_text(files[0]).strip()})
    return {"rules": rules, "results": results, "penalty_results": pen_results, "successors": successors,
            "new_articles": new_articles, "uncited_admin": uncited_admin, "common_refs": common_refs, "byl_texts": byl_texts}
