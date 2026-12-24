"""체크리스트 근거 조문 현행화 도구 (1단계: 추출 → 조회 → 비교 리포트).

사용법:
    python run.py "체크리스트.xlsx"
    python run.py "체크리스트.xlsx" --byl-dir "..\\검증" --out out

원본 엑셀은 읽기만 한다. 결과는 out 폴더에 엑셀 리포트와 JSON으로 나온다.
"""
import argparse
import datetime
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import compare  # noqa: E402
import extract  # noqa: E402
import report  # noqa: E402
from lawapi import URL, LawApi  # noqa: E402


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="체크리스트의 근거 조문을 현행 법령과 대조해 리포트를 만든다.")
    p.add_argument("xlsx", help="체크리스트 엑셀 파일")
    p.add_argument("--out", default=str(HERE / "out"), help="결과를 둘 폴더 (기본: out)")
    p.add_argument("--byl-dir", default=None, help="별표 원문 txt가 있는 폴더. 파일 이름이 '[별표 3] …(규정 이름).txt' 꼴이어야 한다")
    p.add_argument("--refresh", action="store_true", help="오늘 저장해 둔 조회 결과를 쓰지 않고 법제처를 다시 부른다")
    args = p.parse_args(argv)

    src = Path(args.xlsx)
    if not src.is_file():
        sys.exit(f"파일을 찾지 못했습니다: {src}")
    settings_path = HERE / "settings.json"
    settings = json.loads(settings_path.read_text(encoding="utf-8")) if settings_path.exists() else {}

    byl_dir = args.byl_dir
    if not byl_dir and settings.get("별표_폴더"):  # 따로 주지 않으면 설정 파일에 적은 폴더를 쓴다(도구 폴더 기준 경로)
        cand = (HERE / settings["별표_폴더"]).resolve()
        byl_dir = str(cand) if cand.is_dir() else None

    out_dir = Path(args.out)
    report.stop_if_same(src, *report.result_files(out_dir, f"{datetime.date.today():%Y%m%d}"))
    report.stop_if_open(out_dir / f"현행화_리포트_{datetime.date.today():%Y%m%d}.xlsx")
    print(f"[1/3] 엑셀 읽기: {src.name}")
    layout, items, cites, orphans, pen_cites = extract.load(src)
    print(f"  시트 '{layout['sheet']}', 점검항목 {len(items)}개, 법령 열 {len(layout['law_cols'])}개, 조문 인용 {len(cites)}건, 처벌 조문 인용 {len(pen_cites)}건")
    dup = extract.duplicate_message(items)
    if dup:
        sys.exit(dup)

    print("[2/3] 법제처 조회와 대조")
    api = LawApi(HERE / "cache", url=settings.get("서버_주소") or URL, refresh=args.refresh)
    data = compare.analyze(api, layout, cites, settings, byl_dir=byl_dir, pen_cites=pen_cites)
    results = data["results"]
    print(f"  조회: 새로 호출 {api.stats['호출']}건, 저장분 재사용 {api.stats['캐시']}건, 실패 {api.stats['실패']}건")

    print("[3/3] 리포트 쓰기")
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.date.today().strftime("%Y%m%d")
    xlsx_out = out_dir / f"현행화_리포트_{stamp}.xlsx"
    json_out = out_dir / f"현행화_결과_{stamp}.json"
    report.write(xlsx_out, src.name, layout, items, data, orphans, api.stats)
    payload = dict({"source": src.name, "layout": layout, "items": items}, **data)
    if api.stats["실패"]:  # 다음 단계가 경고할 수 있게 적어 둔다. 실패가 없으면 결과 파일은 전과 똑같다
        payload["lookup_failed"] = api.stats["실패"]
    json_out.write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding="utf-8")

    counts = {}
    for r in results:
        counts[r["verdict"]] = counts.get(r["verdict"], 0) + 1
    print("  판정: " + ", ".join(f"{v} {counts[v]}" for v in compare.SEVERITY if v in counts))
    print(f"  리포트: {xlsx_out}")
    print(f"  JSON:   {json_out}")
    if api.stats["실패"]:
        print(f"  ※ 법제처 조회 실패 {api.stats['실패']}건: 이 결과는 현행화가 덜 된 것입니다. 잠시 뒤 다시 실행하면 실패한 것만 다시 조회합니다.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
