"""결과를 엑셀 리포트로 쓴다. 원본 체크리스트는 건드리지 않고 새 파일을 만든다."""
import datetime
import os
from collections import Counter, defaultdict

from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from compare import BYL_SAME, SEVERITY, V_CHANGED, V_DEL, V_ERR, V_NOART, V_NORULE, V_OTHER, V_REPLACED, V_SAME

FILL = {V_SAME: None, V_OTHER: "FFF2CC", V_CHANGED: "FCE4D6", V_REPLACED: "F8CBAD", V_NOART: "F8CBAD",
        V_DEL: "F4B084", V_NORULE: "F4B084", V_ERR: "D9D9D9"}
MEANING = {
    V_SAME: "인용한 문장이 현행 조문에 그대로 있음. 고칠 것 없음.",
    V_OTHER: "인용한 문장은 그대로지만 같은 조에 새 항이 생기거나 다른 항이 바뀜. 점검항목에 반영할 내용인지 확인.",
    V_CHANGED: "인용한 문장이 현행 조문과 다름. 표현만 바뀐 것인지 의무가 바뀐 것인지 확인.",
    V_REPLACED: "같은 번호에 전혀 다른 내용의 조문이 들어 있음. 옮겨 간 곳 후보를 확인.",
    V_NOART: "현행 규정에 이 번호의 조문이 없음.",
    V_DEL: "조문이 삭제됨. 대체 근거가 있는지, 항목을 유지할지 확인.",
    V_NORULE: "규정 자체를 현행 검색에서 찾지 못함(폐지 추정). 후속 규정을 확인.",
    V_ERR: "법제처 조회에 실패함. 다시 실행해 확인.",
}
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MAX_CELL = 6000


def _clean(v):
    if isinstance(v, (list, tuple)):
        v = "\n".join(str(x) for x in v)
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub("", v)
        if len(v) > MAX_CELL:
            v = v[:MAX_CELL] + "\n…(길어서 줄임. 출처에서 전문 확인)"
    return v


def _date(s):
    return f"{s[:4]}. {int(s[4:6])}. {int(s[6:8])}." if s and len(s) == 8 and s.isdigit() else (s or "")


def _table(ws, headers, rows, widths, verdict_col=None, start=1):
    for j, h in enumerate(headers, 1):
        c = ws.cell(start, j, h)
        c.fill, c.font, c.border = HEAD_FILL, HEAD_FONT, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
    for i, row in enumerate(rows, start + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, _clean(v))
            c.border = BORDER
            c.alignment = Alignment(vertical="top", wrap_text=True)
        if verdict_col is not None:
            color = FILL.get(row[verdict_col])
            if color:
                ws.cell(i, verdict_col + 1).fill = PatternFill("solid", fgColor=color)
    ws.freeze_panes = ws.cell(start + 1, 1)
    if rows:
        ws.auto_filter.ref = f"A{start}:{get_column_letter(len(headers))}{start + len(rows)}"


def _worst(verdicts):
    return max(verdicts, key=SEVERITY.index) if verdicts else ""


def detail_rows(results):
    """인용 한 건을 한 줄로: '인용별 상세'와 '처벌 조문' 시트가 같이 쓴다."""
    rows = []
    for r in results:
        if r["verdict"] == V_CHANGED:
            old = [p["old"] for p in r["pairs"]]
            new = [p["new"] or "(대응하는 문장을 찾지 못함: 삭제되었거나 다른 곳으로 옮겨짐)" for p in r["pairs"]]
        else:
            old, new = r["lines"], []
        mv = r["move"]
        move = ""
        if mv:
            move = f"{mv['rule']} {mv['label']}({mv['title']})\n제목 유사도 {mv['score']:.2f}" + ("" if mv["strong"] else ", 약한 후보")
            if mv["from_setting"]:
                move += "\n※ 후속 규정은 설정 파일에 적어 둔 값입니다. 맞는지 확인하세요."
        byl = f"{r['byl']['status']}: {r['byl']['detail']}" if r.get("byl") else ""
        rows.append([r["code"], r["cell"], r["rule"], f"{r['label']}({r['title']})", r["verdict"], r["explain"], old, new,
                     r["cited_changes"], r["new_parts"], r["other_changes"], r["renumbered"], move, byl,
                     r["cur_title"], _date(r["cur_ef"]), r["cur_text"], r["source"]])
    return rows


DETAIL_HEADS = ["항목코드", "셀", "규정(체크리스트 표기)", "조문", "판정", "무엇이 달라졌나", "체크리스트에 적힌 문장",
                "현행에서 대응하는 문장", "인용한 항의 변경\n(법제처 신구 대비)", "같은 조에 새로 생긴 항·호", "같은 조의 그 밖의 변경",
                "번호만 바뀐 곳", "옮겨 간 곳 후보", "별표", "현행 조문 제목", "현행 시행일", "현행 조문 전문", "출처"]
DETAIL_WIDTHS = [10, 7, 22, 26, 16, 38, 60, 60, 60, 50, 50, 18, 34, 28, 22, 13, 70, 30]


def write(path, source_name, layout, items, data, orphans, stats):
    rules, results, pen_results = data["rules"], data["results"], data["penalty_results"]
    new_articles, uncited_admin = data["new_articles"], data["uncited_admin"]
    wb = Workbook()

    # ------------------------------------------------------------ 요약
    ws = wb.active
    ws.title = "요약"
    total = Counter(r["verdict"] for r in results)
    by_item = defaultdict(list)
    for r in results:
        by_item[r["code"]].append(r)
    need = sum(1 for it in items if any(r["verdict"] != V_SAME or (r["byl"] and r["byl"]["status"] != BYL_SAME) for r in by_item[it["code"]])
               or any(r["code"] == it["code"] and r["verdict"] != V_SAME for r in pen_results))
    info = [
        ("대상 파일", source_name),
        ("대상 시트", layout["sheet"]),
        ("실행일", datetime.date.today().strftime("%Y. %m. %d.").replace(". 0", ". ")),
        ("조회한 곳", "법제처 법령 MCP 서버(https://www.law.go.kr/lawmcp), LLM 없이 코드로 직접 호출"),
        ("점검항목", f"{len(items)}개 (근거 조문에 확인할 것이 있는 항목 {need}개)"),
        ("근거 조문 인용", f"{len(results)}건 (셀 {len({r['cell'] for r in results})}개, 서로 다른 조문 {len({(r['col'], r['label']) for r in results})}개)"),
        ("처벌 조문 인용", f"{len(pen_results)}건 (그대로 {sum(1 for r in pen_results if r['verdict'] == V_SAME)}건, 나머지는 '처벌 조문' 시트)"),
        ("기준일 이후 신설 조문", f"{len(new_articles)}개 (법률·시행령, '추가 검토 후보' 시트)"),
        ("법제처 조회", f"새로 호출 {stats['호출']}건, 저장분 재사용 {stats['캐시']}건, 실패 {stats['실패']}건"),
    ]
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 30
    for j in range(3, 14):
        ws.column_dimensions[get_column_letter(j)].width = 14
    ws["A1"] = "체크리스트 근거 조문 현행화 리포트"
    ws["A1"].font = Font(bold=True, size=14)
    row = 3
    for k, v in info:
        ws.cell(row, 1, k).font = Font(bold=True)
        ws.cell(row, 2, v)
        row += 1

    row += 1
    ws.cell(row, 1, "판정별 건수와 뜻").font = Font(bold=True, size=12)
    row += 1
    for v in reversed(SEVERITY):
        c = ws.cell(row, 1, v)
        if FILL[v]:
            c.fill = PatternFill("solid", fgColor=FILL[v])
        ws.cell(row, 2, f"{total.get(v, 0)}건")
        ws.cell(row, 3, MEANING[v])
        row += 1

    row += 1
    ws.cell(row, 1, "규정별 현황").font = Font(bold=True, size=12)
    row += 1
    heads = ["열", "체크리스트의 규정 이름", "종류", "체크리스트 기준일", "현행 시행일", "그 사이 개정 횟수", "인용 수"] + list(reversed(SEVERITY)) + ["비고"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(row, j, h)
        c.fill, c.font, c.border = HEAD_FILL, HEAD_FONT, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    kind_name = {"law": "법률·시행령", "admin": "고시", "none": "찾지 못함", "error": "조회 실패"}
    for col, rule in rules.items():
        row += 1
        cnt = Counter(r["verdict"] for r in results if r["col"] == col)
        vals = [col, rule["name"] + (f"\n→ 현행 이름: {rule['official']}" if rule["official"] != rule["name"] and rule["kind"] in ("law", "admin") else ""),
                kind_name[rule["kind"]], _date(rule["date"]), _date(rule["ef"]),
                rule["amend_count"] if rule["amend_count"] is not None else ("조회 불가" if rule["kind"] == "admin" else ""),
                sum(cnt.values())] + [cnt.get(v, 0) or "" for v in reversed(SEVERITY)] + [rule["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, _clean(v))
            c.border = BORDER
            c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.column_dimensions[get_column_letter(len(heads))].width = 50

    row += 2
    ws.cell(row, 1, "읽을 때 주의할 점").font = Font(bold=True, size=12)
    notes = [
        "이 리포트는 근거 조문이 어떻게 달라졌는지만 보여 줍니다. 점검항목을 고칠지는 사람이 판단하거나 다음 단계(LLM 판단)에서 다룹니다.",
        "고시는 과거 시점 원문을 조회할 수 없습니다. 그래서 '그대로'로 나온 고시 조문에도 인용하지 않은 항이 새로 생겼을 수 있습니다. '현행 조문 전문' 칸으로 확인하세요.",
        "고시 별표는 서버가 본문을 주지 않습니다. 별표 원문 파일(txt)을 준 경우에만 대조했습니다. '별표와 다름'은 개정일 수도, 체크리스트 오타일 수도 있습니다.",
        "'추가 검토 후보'는 기준일 뒤에 새로 생긴 법률·시행령 조문입니다. 수탁사 점검과 관계없는 조문도 섞여 있으니 골라서 보세요.",
        "'옮겨 간 곳 후보'는 조문 제목이 비슷한 것을 찾은 것일 뿐입니다. 내용이 같은지는 확인이 필요합니다.",
        "'체크리스트 원문 점검' 시트는 체크리스트에 적힌 문장이 기준일 당시 법제처 원문과 다른 곳입니다(오타 또는 더 옛 판본).",
        "'처벌 조문' 시트는 처벌 조문 칸에 붙여 넣은 조문을 같은 방식으로 대조한 것입니다. 처벌 수준 칸의 금액·기간은 AI 판단이 있을 때만 수정 제안과 반영 내역을 냅니다.",
    ]
    for n in notes:
        row += 1
        ws.cell(row, 1, "•")
        ws.cell(row, 2, n)
    if orphans:
        row += 2
        ws.cell(row, 1, "조문으로 읽지 못한 줄").font = Font(bold=True)
        for cell, line in orphans[:30]:
            row += 1
            ws.cell(row, 1, cell)
            ws.cell(row, 2, _clean(line))

    # ------------------------------------------------------------ 항목별
    ws = wb.create_sheet("항목별")
    cols = list(rules)
    pen_by_item = defaultdict(list)
    for r in pen_results:
        pen_by_item[r["code"]].append(r["verdict"])
    heads = ["항목코드", "영역", "점검항목"] + [f"{c}열\n{rules[c]['name']}" for c in cols] + ["확인할 근거 수", "별표", "처벌 조문", "확인 필요"]
    rows = []
    for it in items:
        rs = by_item[it["code"]]
        per = [_worst([r["verdict"] for r in rs if r["col"] == c]) for c in cols]
        byl = sorted({r["byl"]["status"] for r in rs if r["byl"]})
        n = sum(1 for r in rs if r["verdict"] != V_SAME)
        pen = _worst(pen_by_item[it["code"]])
        flag = "예" if n or any(b != BYL_SAME for b in byl) or pen not in ("", V_SAME) else ""
        rows.append([it["code"], it.get("영역", ""), it.get("점검항목", "")] + per + [n or "", ", ".join(byl), pen, flag])
    _table(ws, heads, rows, [10, 12, 44] + [16] * len(cols) + [10, 16, 16, 9])
    for i, row_vals in enumerate(rows, 2):
        for j, v in enumerate(row_vals, 1):
            if j > 3 and FILL.get(v):
                ws.cell(i, j).fill = PatternFill("solid", fgColor=FILL[v])
    ws.row_dimensions[1].height = 62

    # ------------------------------------------------------------ 인용별 상세 / 처벌 조문
    ws = wb.create_sheet("인용별 상세")
    _table(ws, DETAIL_HEADS, detail_rows(results), DETAIL_WIDTHS, verdict_col=4)
    if pen_results:
        ws = wb.create_sheet("처벌 조문")
        _table(ws, DETAIL_HEADS, detail_rows(pen_results), DETAIL_WIDTHS, verdict_col=4)

    # ------------------------------------------------------------ 신설 조문 / 고시 미인용 조문
    ws = wb.create_sheet("추가 검토 후보")
    rows = [[u["col"], u["rule"], u["label"], u["title"], ""] for u in new_articles]
    _table(ws, ["열", "법령", "기준일 이후 새로 생긴 조문", "제목", "점검항목 추가 여부(검토자 기입)"], rows, [6, 40, 24, 56, 34])

    if uncited_admin:
        ws = wb.create_sheet("고시 미인용 조문(참고)")
        ws["A1"] = "고시는 과거 원문을 조회할 수 없어 새로 생긴 조문인지 가릴 수 없습니다. 현행 조문 가운데 체크리스트가 인용하지 않는 것을 참고용으로 모았습니다."
        rows = [[u["col"], u["rule"], u["label"], u["title"], u["note"]] for u in uncited_admin]
        _table(ws, ["열", "고시", "조문", "제목", "비고"], rows, [6, 36, 14, 56, 44], start=3)

    # ------------------------------------------------------------ 체크리스트 원문 점검
    ws = wb.create_sheet("체크리스트 원문 점검")
    rows = []
    for r in results:
        for l in r["baseline_miss"]:
            rows.append([r["code"], r["cell"], r["rule"], r["label"], _date(r["date"]), l])
    _table(ws, ["항목코드", "셀", "규정", "조문", "체크리스트 기준일", "기준일 당시 법제처 원문에 없는 문장"], rows, [10, 7, 30, 14, 16, 110])

    # ------------------------------------------------------------ 별표
    byl_rows = []
    for r in results:
        if r["byl"]:
            pairs = r["byl"]["pairs"]
            byl_rows.append([r["code"], r["cell"], r["rule"], f"별표 {r['byl_no']}", r["byl"]["status"], r["byl"]["detail"],
                             [p["old"] for p in pairs], [p["new"] or "(가까운 줄을 찾지 못함)" for p in pairs]])
    if byl_rows:
        ws = wb.create_sheet("별표")
        _table(ws, ["항목코드", "셀", "규정", "별표", "결과", "설명", "체크리스트에 적힌 줄", "별표 원문에서 가장 가까운 줄"],
               byl_rows, [10, 7, 24, 10, 16, 50, 80, 80])

    wb.save(path)


# ---------------------------------------------------------------- AI 판단 시트(4단계)

J_FILL = {"수정": "FFF2CC", "삭제 검토": "F4B084"}
J_SHEETS = ("AI 판단(항목별)", "AI 판단(인용별)")


def stop_if_open(*paths):
    """결과 엑셀이 Excel에 열려 있으면 덮어쓸 수 없다. 긴 오류 대신 무엇을 닫으면 되는지 알려 주고 멈춘다."""
    locked = []
    for p in map(Path, paths):
        if p.exists():
            try:
                with open(p, "r+b"):
                    pass
            except PermissionError:
                locked.append(p.name)
    if locked:
        raise SystemExit("다음 파일이 Excel에 열려 있어 새로 쓸 수 없습니다. Excel에서 닫은 뒤 다시 실행하세요: " + ", ".join(locked))


def result_files(out_dir, stamp):
    """그 날짜에 이 도구가 out 폴더에 새로 쓰는 엑셀 세 개."""
    return [Path(out_dir) / f"현행화_{name}_{stamp}.xlsx" for name in ("리포트", "체크리스트_검토용", "체크리스트")]


def stop_if_same(src, *paths):
    """넣은 엑셀이 이 도구가 새로 쓰는 결과 파일과 같은 파일이면 멈춘다.

    오늘 만든 반영본을 out 폴더에 둔 채 그대로 다시 넣으면, 읽고 있는 파일 위에 결과를 쓰게 되어 그 파일이 망가진다.
    """
    here = os.path.normcase(os.path.abspath(src))
    for p in map(Path, paths):
        same = os.path.normcase(os.path.abspath(p)) == here
        if not same and p.exists():
            try:
                same = os.path.samefile(src, p)
            except OSError:
                same = False
        if same:
            raise SystemExit(f"넣은 엑셀이 이 도구가 새로 쓰는 결과 파일({p.name})과 같은 파일입니다. 그대로 돌리면 이 파일이 지워지므로 멈췄습니다.\n"
                             "이 파일을 다른 이름으로 저장하거나 out 폴더 밖으로 옮긴 뒤, 그 파일로 다시 실행하세요.")


C_SHEET = "체크리스트 변경 내역"
A_SHEET = "자동화 결과"
A_FILL = {"자동 반영": "C6EFCE", "검토 필요": "FFF2CC", "판단 불가": "F8CBAD"}


def add_changes(path, rows, notes=(), status=None, status_notes=()):
    """엑셀 반영 단계의 결과를 리포트에 붙인다. 다시 돌리면 갈아 끼운다.

    rows: 체크리스트에 써 넣은 변경('체크리스트 변경 내역' 시트)
    status: 항목별 자동화 상태 행('자동화 결과' 시트. 변경 내역 바로 앞에 둔다). 없으면 그 시트는 만들지 않는다
    """
    fresh = not Path(path).exists()
    wb = Workbook() if fresh else load_workbook(path)
    for name in (C_SHEET, A_SHEET):
        if name in wb.sheetnames:
            del wb[name]
    at = 0 if fresh else 1 + sum(1 for n in J_SHEETS if n in wb.sheetnames)
    if status is not None:
        ws = wb.create_sheet(A_SHEET, at)
        at += 1
        for i, note in enumerate(status_notes, 1):
            ws.cell(i, 1, note).font = Font(bold=i == 1, color="C00000")
        start = len(status_notes) + 2
        _table(ws, ["항목코드", "행", "자동화 상태", "까닭", "AI 판정", "고친 조문 칸", "고친 문구 칸", "고친 처벌 수준 칸",
                    "반영 전에 확인할 것", "참고"], [list(r) for r in status], [10, 6, 12, 90, 14, 9, 9, 9, 60, 60], start=start)
        for i, row in enumerate(status, start + 1):
            if A_FILL.get(row[2]):
                ws.cell(i, 3).fill = PatternFill("solid", fgColor=A_FILL[row[2]])
    ws = wb.create_sheet(C_SHEET, at)
    for i, note in enumerate(notes, 1):
        ws.cell(i, 1, note).font = Font(bold=i == 1, color="C00000")
    _table(ws, ["항목코드", "셀", "구분", "조문", "바꾸기 전", "바꾼 뒤", "근거", "비고"], [list(r) for r in rows],
           [10, 7, 14, 30, 60, 60, 22, 54], start=len(notes) + 2)
    if fresh and "Sheet" in wb.sheetnames:
        del wb["Sheet"]
    wb.save(path)


def _edits_text(answer, field, legacy_key):
    """AI가 낸 문구 수정을 사람이 읽을 글로 푼다. 옛 형식 답(revised_*)도 읽는다."""
    out = []
    for e in answer.get("edits") or []:
        if e.get("field") != field:
            continue
        if e.get("old") and e.get("new"):
            out.append(f"기존: {e['old']}\n→ 수정: {e['new']}")
        elif e.get("old"):
            out.append(f"삭제: {e['old']}")
        elif e.get("new"):
            out.append(f"추가: {e['new']}" + (f"\n(넣을 곳: \"{e['after']}\" 다음)" if e.get("after") else "\n(넣을 곳: 맨 끝)"))
    return "\n\n".join(out) or answer.get(legacy_key)


def add_judgments(path, items, judgments, model, notes=()):
    """AI 판단 결과를 리포트에 시트 두 장으로 붙인다. 다시 돌리면 갈아 끼운다.

    notes: 모든 항목에 공통인 안내(후속 규정 확인 등). 항목마다 되풀이하지 않고 머리말 아래 한 줄로 적는다.
    """
    fresh = not Path(path).exists()
    wb = Workbook() if fresh else load_workbook(path)
    for name in J_SHEETS:
        if name in wb.sheetnames:
            del wb[name]
    info = {it["code"]: it for it in items}
    note = f"AI({model})가 제안한 판단입니다. 체크리스트에 반영하기 전에 사람이 확인하세요."

    ws = wb.create_sheet(J_SHEETS[0], 0 if fresh else 1)
    ws["A1"] = note
    ws["A1"].font = Font(bold=True, color="C00000")
    ws["A2"] = " ".join(notes)
    ws["A2"].font = Font(color="C00000")
    rows = []
    for j in judgments:
        it, a = info.get(j["code"], {}), j["answer"] or {}
        extra = list(j["problems"])
        if not j["ok"]:
            extra.insert(0, f"판단 실패: {j['error']}")
        if j.get("source") == "코드":
            extra.append("근거가 모두 그대로여서 AI 호출 없이 처리")
        pen = a.get("penalty") or {}
        checks = a.get("checks") or {}
        memo = list(checks.get("notes") or []) + list(a.get("human_check") or [])  # 옛 형식의 확인사항은 참고로 본다
        rows.append([j["code"], it.get("영역", ""), it.get("점검항목", ""), a.get("verdict", ""), a.get("reason", ""),
                     _edits_text(a, "점검항목", "revised_item"), _edits_text(a, "상세 설명", "revised_detail"),
                     _edits_text(a, "진단 기준", "revised_criteria"),
                     ["• " + x for x in a.get("new_duties", [])], pen.get("needs_fix", ""),
                     "\n".join([pen.get("note", "")] + [
                         f"• {f['cell']}칸 → {f['value'] or '(비움)'}" + (f" (근거 줄 {', '.join(f['evidence'])})" if f.get("evidence") else "")
                         for f in pen.get("fixes") or []]),
                     ["• " + x for x in checks.get("blocking") or []], ["• " + x for x in memo],
                     a.get("confidence", ""), a.get("missing_info"), extra])
    _table(ws, ["항목코드", "영역", "점검항목", "판정", "이유", "점검항목 수정안", "상세 설명 수정안", "진단 기준 수정안",
                "새로 반영할 의무", "처벌 수준 정정", "처벌 수준 설명", "반영 전에 확인할 것", "참고", "확신도", "자료가 부족했던 점", "비고"],
           rows, [10, 12, 40, 10, 56, 44, 44, 44, 44, 10, 50, 50, 50, 8, 36, 30], start=3)
    for i, row in enumerate(rows, 4):
        if J_FILL.get(row[3]):
            ws.cell(i, 4).fill = PatternFill("solid", fgColor=J_FILL[row[3]])
        if row[9] == "예":
            ws.cell(i, 10).fill = PatternFill("solid", fgColor="FFF2CC")

    ws = wb.create_sheet(J_SHEETS[1], 1 if fresh else 2)
    ws["A1"] = note
    ws["A1"].font = Font(bold=True, color="C00000")
    ws["A2"] = " ".join(notes)
    ws["A2"].font = Font(color="C00000")
    rows = []
    for j in judgments:
        answered = {c["id"]: c for c in (j["answer"] or {}).get("citations", [])}
        for cid, c in j["cite_info"].items():
            a = answered.get(cid, {})
            picked = (j.get("cite_lines") or {}).get(cid) or []
            shown, last = [], None
            for p in picked:  # 고른 줄을 조문별로 묶어 보여 준다
                if (p["rule"], p["label"]) != last:
                    last = (p["rule"], p["label"])
                    shown.append(f"[{p['rule']} {p['label']}({p['title']})]")
                shown.append(p["text"])
            rows.append([j["code"], c["cell"], c["rule"], f"{c['label']}({c['title']})", "처벌 조문" if cid.startswith("p") else "근거 조문",
                         c["verdict"], a.get("type", "(답 없음)"), a.get("note", ""), a.get("replacement"), "\n".join(shown)])
    _table(ws, ["항목코드", "셀", "규정(체크리스트 표기)", "조문", "구분", "코드 대조 결과", "AI가 본 유형", "설명", "대신 쓸 현행 조문",
                "칸에 실을 현행 문장(AI가 고른 줄)"],
           rows, [10, 7, 24, 28, 10, 18, 12, 70, 36, 80], start=3)
    type_fill = {"실질 변경": "FCE4D6", "근거 소멸": "F4B084", "번호 이동": "DDEBF7", "(답 없음)": "D9D9D9"}
    for i, row in enumerate(rows, 4):
        if FILL.get(row[5]):
            ws.cell(i, 6).fill = PatternFill("solid", fgColor=FILL[row[5]])
        if type_fill.get(row[6]):
            ws.cell(i, 7).fill = PatternFill("solid", fgColor=type_fill[row[6]])
    if fresh and "Sheet" in wb.sheetnames:
        del wb["Sheet"]
    wb.save(path)
