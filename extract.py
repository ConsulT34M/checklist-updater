"""1단계: 체크리스트 엑셀에서 근거 조문 인용을 뽑는다.

법령 열은 머리글의 "법령명 ('20. 08. 05 시행)" 형식으로 찾고,
셀 안에서는 줄 첫머리의 "제N조(제목)"으로 조문을 나눈다.
한 셀에 조문이 여러 개면 인용도 여러 개가 된다.
"""
import hashlib
import json
import re

import openpyxl
from openpyxl.utils import get_column_letter

HEAD = re.compile(r"^\s*제\s*(\d+)\s*조(?:\s*의\s*(\d+))?\s*\(([^)]*)\)\s*")
HDR = re.compile(r"^(.*?)\s*\(\s*['’‘`]?\s*(\d{2,4})\s*\.\s*(\d{1,2})\s*\.\s*(\d{1,2})\s*\.?\s*시행\s*\)\s*$", re.S)
BYL = re.compile(r"^\s*[\[<(〔]?\s*별표\s*(\d+(?:\s*의\s*\d+)?)")
CODE = re.compile(r"^[A-Z]{2,4}-\d{2,4}$")
CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"
PEN_KINDS = ("과징금", "징역", "벌금", "과태료")
PEN_SUBS = ("개법", "신법")  # 처벌 수준 칸의 작은 머리글: 개인정보보호법 / 신용정보법
TAG = re.compile(r"^\s*\[([^\[\]]+)\]\s*$")  # 처벌 조문 칸의 "[개인정보보호법]" 같은 법령 이름표

# 머리글(공백 제거) → 항목 정보 이름
ITEM_LABELS = {"영역": "영역", "분류기준": "분류", "상세분류기준": "상세분류", "점검항목": "점검항목",
               "점검항목상세설명": "상세설명", "관련증적": "증적", "진단기준": "진단기준"}


def _squash(v):
    return re.sub(r"\s+", "", str(v)) if v is not None else ""


def parse_header(text):
    """'개인정보보호법\\n('20. 08. 05 시행)' → ('개인정보보호법', '20200805')"""
    raw = re.sub(r"\s+", " ", str(text)).strip()
    m = HDR.match(raw)
    if not m:
        return None
    y = int(m.group(2))
    y = y + 2000 if y < 100 else y
    return m.group(1).strip(), f"{y:04d}{int(m.group(3)):02d}{int(m.group(4)):02d}"


def find_layout(wb):
    """법령 열이 2개 이상 있는 머리글 행을 찾아 시트·열 배치를 돌려준다."""
    for ws in wb.worksheets:
        for r in range(1, min(ws.max_row, 20) + 1):
            laws = {}
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and "시행" in v:
                    parsed = parse_header(v)
                    if parsed:
                        laws[get_column_letter(c)] = {"name": parsed[0], "date": parsed[1]}
            if len(laws) < 2:
                continue
            item_cols, code_col = {}, None
            for c in range(1, ws.max_column + 1):
                label = _squash(ws.cell(r, c).value)
                if label in ITEM_LABELS:
                    item_cols[ITEM_LABELS[label]] = get_column_letter(c)
                if "CODE" in label.upper() or label in ("항목코드", "코드"):
                    code_col = get_column_letter(c)
            if code_col is None:  # 머리글로 못 찾으면 값 모양으로 찾는다
                for c in range(1, ws.max_column + 1):
                    vals = [ws.cell(rr, c).value for rr in range(r + 1, min(ws.max_row, r + 30) + 1)]
                    if sum(1 for v in vals if isinstance(v, str) and CODE.match(v.strip())) >= 3:
                        code_col = get_column_letter(c)
                        break
            if code_col is None:
                continue
            rows = [rr for rr in range(r + 1, ws.max_row + 1)
                    if isinstance(ws[f"{code_col}{rr}"].value, str) and CODE.match(ws[f"{code_col}{rr}"].value.strip())]
            # 처벌 수준 칸(과징금·징역·벌금·과태료 × 개법·신법)과 처벌 조문을 붙여 넣은 칸
            pen_levels, pen_text_col, group = [], None, None
            for c in range(1, ws.max_column + 1):
                top, sub = _squash(ws.cell(r, c).value), _squash(ws.cell(r + 1, c).value)
                if top:
                    group = top if top in PEN_KINDS else None
                    if sum(k in top for k in PEN_KINDS) >= 2:
                        pen_text_col = get_column_letter(c)
                if group and sub in PEN_SUBS:
                    pen_levels.append({"col": get_column_letter(c), "kind": group, "law": sub})
            return {"sheet": ws.title, "header_row": r, "code_col": code_col, "law_cols": laws, "item_cols": item_cols,
                    "rows": rows, "pen_level_cols": pen_levels, "pen_text_col": pen_text_col}
    raise ValueError("법령 열 머리글(예: \"개인정보보호법 ('20. 08. 05 시행)\")이 있는 시트를 찾지 못했습니다.")


def split_cell(text):
    """셀 하나를 조문 단위로 나눈다. 반환: (인용 목록, 조문 제목 앞에 떠 있는 줄 목록)"""
    cites, orphans, cur = [], [], None
    for line in str(text).split("\n"):
        if not line.strip():
            continue
        m = HEAD.match(line)
        if m:
            cur = {"no": int(m.group(1)), "branch": m.group(2) or "", "title": m.group(3).strip(),
                   "lines": [], "byl_no": "", "byl_lines": []}
            cites.append(cur)
            rest = line[m.end():].strip()
            if rest:
                cur["lines"].append(rest)
        elif cur is None:
            orphans.append(line.strip())
        elif cur["byl_lines"] or BYL.match(line):  # 별표 표시가 나오면 그 뒤는 모두 별표 내용
            if not cur["byl_lines"]:
                cur["byl_no"] = re.sub(r"\s+", "", BYL.match(line).group(1))
            cur["byl_lines"].append(line.strip())
        else:
            cur["lines"].append(line.strip())
    return cites, orphans


def split_penalty(text):
    """처벌 조문 칸을 조문 단위로 나눈다. "[개인정보보호법]" 같은 이름표가 그 아래 조문의 법령을 정한다."""
    cites, tag, cur = [], "", None
    for line in str(text).split("\n"):
        if not line.strip():
            continue
        t = TAG.match(line)
        if t:
            tag, cur = t.group(1).strip(), None
            continue
        m = HEAD.match(line)
        if m:
            cur = {"no": int(m.group(1)), "branch": m.group(2) or "", "title": m.group(3).strip(),
                   "lines": [], "byl_no": "", "byl_lines": [], "tag": tag}
            cites.append(cur)
            rest = line[m.end():].strip()
            if rest:
                cur["lines"].append(rest)
        elif cur is not None:
            cur["lines"].append(line.strip())
    return cites


def label_of(c):
    return f"제{c['no']}조" + (f"의{c['branch']}" if c["branch"] else "")


def cited_hang(lines):
    """발췌 줄 첫머리의 ①②… 로 인용한 항 번호를 모은다. 표시가 없으면 빈 집합(조 전체로 본다)."""
    return {CIRCLED.index(l[0]) + 1 for l in lines if l and l[0] in CIRCLED}


def sheet_fingerprint(wb, sheet_name):
    """셀 값과 데이터 유형을 바탕으로 대상 시트의 안정적인 지문을 만든다.

    엑셀 파일의 ZIP 메타데이터나 서식 전체를 지문에 넣지 않고, 반영 결과에 영향을
    주는 셀 값만 넣는다. 따라서 엑셀을 단순히 다시 저장한 경우에는 통과시키면서,
    점검항목·조문·처벌 수준을 다른 파일로 바꿔 끼운 경우는 잡을 수 있다.
    """
    ws = wb[sheet_name]
    cells = []
    for row in ws.iter_rows():
        for cell in row:
            # 빈 문자열만 든 칸은 빈칸으로 본다. 다른 도구로 다시 저장하면 빈칸이 되므로
            # 지문에 넣으면 내용이 같은 파일도 다르다고 판단하게 된다.
            if cell.value is None or cell.value == "":
                continue
            cells.append((cell.coordinate, cell.data_type, cell.value))
    raw = json.dumps(cells, ensure_ascii=False, sort_keys=False, default=str, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def duplicate_message(items):
    """같은 항목코드가 여러 행에 있으면 멈추면서 보여 줄 안내문을, 없으면 빈 글자를 돌려준다.

    대조 결과·AI 판단·자동화 상태를 모두 항목코드로 묶기 때문에, 코드가 겹치면 두 행의 결과가 섞이고
    한 행은 상태 없이 확정되어 버린다. 그래서 겹치는 코드가 있으면 시작하지 않는다.
    """
    rows = {}
    for it in items:
        rows.setdefault(it["code"], []).append(it["row"])
    dup = {code: r for code, r in rows.items() if len(r) > 1}
    if not dup:
        return ""
    return ("항목코드가 겹치는 행이 있어 멈췄습니다: "
            + ", ".join(f"{code}({', '.join(f'{r}행' for r in rs)})" for code, rs in dup.items())
            + "\n이 도구는 결과를 항목코드로 묶기 때문에, 코드가 같으면 두 행의 결과가 섞입니다. "
              "엑셀에서 코드를 서로 다르게 고친 뒤 다시 실행하세요.")


def load(path):
    wb = openpyxl.load_workbook(path)
    layout = find_layout(wb)
    layout["source_fingerprint"] = sheet_fingerprint(wb, layout["sheet"])
    ws = wb[layout["sheet"]]
    items, cites, orphans, pen_cites = [], [], [], []
    for r in layout["rows"]:
        code = ws[f"{layout['code_col']}{r}"].value.strip()
        item = {"code": code, "row": r}
        for name, col in layout["item_cols"].items():
            v = ws[f"{col}{r}"].value
            item[name] = str(v).strip() if v is not None else ""
        item["처벌수준"] = []
        for p in layout["pen_level_cols"]:
            v = ws[f"{p['col']}{r}"].value  # 빈 칸도 넘긴다. "칸이 없다"와 "칸은 있는데 비었다"는 다르다
            item["처벌수준"].append({"종류": p["kind"], "법": p["law"], "값": str(v).strip() if v is not None else "",
                                 "셀": f"{p['col']}{r}"})
        if layout["pen_text_col"]:
            col = layout["pen_text_col"]
            v = ws[f"{col}{r}"].value
            if v is not None and str(v).strip():
                for c in split_penalty(v):
                    c.update({"code": code, "row": r, "col": col, "cell": f"{col}{r}", "rule": c["tag"], "date": None})
                    pen_cites.append(c)
        items.append(item)
        for col, law in layout["law_cols"].items():
            v = ws[f"{col}{r}"].value
            if v is None or not str(v).strip():
                continue
            cs, orph = split_cell(v)
            for c in cs:
                c.update({"code": code, "row": r, "col": col, "cell": f"{col}{r}", "rule": law["name"], "date": law["date"]})
            cites += cs
            orphans += [(f"{col}{r}", o) for o in orph]
    return layout, items, cites, orphans, pen_cites
