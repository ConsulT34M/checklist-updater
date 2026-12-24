"""체크리스트 현행화: 엑셀 하나를 넣으면 현행화된 체크리스트 엑셀까지 한 번에 만든다.

    python update.py "체크리스트.xlsx"
    python update.py "체크리스트.xlsx" --no-ai

순서:
    1) 법제처 대조   run.py    무료
    2) AI 판단       judge.py  Claude API 비용이 든다. 건수와 예상 비용을 보여 주고 계속할지 묻는다
    3) 엑셀 반영     apply.py  무료

--no-ai를 주거나 2)에서 계속하지 않으면, 근거 조문 칸·처벌 조문 칸·머리글 시행일만 고친 체크리스트가 나온다.
원본 엑셀은 고치지 않는다. 결과는 out 폴더에 생긴다.

--yes를 주면 묻지 않고 끝까지 돈다. 사람이 볼 것은 멈춰서 묻지 않고 결과에 남긴다: 리포트의 '자동화 결과' 시트에
항목마다 자동 반영 / 검토 필요 / 판단 불가를 적고, 반영본은 '자동 반영' 항목만 색을 지워 확정한다.
"""
import argparse
import datetime
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="체크리스트 엑셀을 현행 법령에 맞춘 새 엑셀로 만든다(대조 → AI 판단 → 엑셀 반영).")
    ap.add_argument("xlsx", nargs="?", help="체크리스트 엑셀 파일")
    ap.add_argument("--no-ai", action="store_true", help="Claude를 부르지 않는다(무료). 조문 칸과 머리글만 고친다")
    ap.add_argument("--yes", action="store_true", help="AI 판단 비용을 묻지 않고 바로 호출한다")
    ap.add_argument("--only", default="", help="AI 판단을 이 항목코드만 (예: PM-001,PT-014)")
    ap.add_argument("--limit", type=int, default=0, help="AI 판단을 앞에서부터 N개 항목만")
    ap.add_argument("--byl-dir", default=None, help="별표 원문 txt 폴더(생략하면 settings.json의 별표_폴더)")
    ap.add_argument("--refresh", action="store_true", help="오늘 저장해 둔 법제처 조회 결과를 쓰지 않고 다시 부른다")
    ap.add_argument("--final", choices=["passed", "all"], default="passed",
                    help="반영본에서 색을 지워 확정할 범위. passed(기본): '자동 반영' 항목만. all: 모든 항목")
    args = ap.parse_args(argv)
    if not args.xlsx:
        print("체크리스트 엑셀 파일을 알려 주세요.")
        print("  - '체크리스트_현행화.cmd' 아이콘 위로 엑셀 파일을 끌어다 놓거나")
        print('  - python update.py "엑셀 파일 경로" 로 실행합니다.')
        return 1
    src = Path(args.xlsx)
    if not src.is_file():
        print(f"파일을 찾지 못했습니다: {src}")
        return 1

    import apply
    import judge
    import report
    import run

    stamp = datetime.date.today().strftime("%Y%m%d")
    try:  # 결과 파일이 Excel에 열려 있으면 AI 호출(비용)까지 간 뒤에 멈추게 되므로 맨 먼저 확인한다
        report.stop_if_same(src, *report.result_files(HERE / "out", stamp))  # 넣은 엑셀이 결과 파일 자리에 있으면 덮어써서 망가진다
        report.stop_if_open(*report.result_files(HERE / "out", stamp))
    except SystemExit as e:
        print(e)
        return 1
    print("=" * 20, "1/3 법제처 대조 (무료)", "=" * 20)
    run.main([str(src)] + (["--byl-dir", args.byl_dir] if args.byl_dir else []) + (["--refresh"] if args.refresh else []))
    result = HERE / "out" / f"현행화_결과_{stamp}.json"
    if not result.is_file():  # 자정을 넘긴 경우 등: 가장 최근 결과를 쓴다
        result = max((HERE / "out").glob("현행화_결과_*.json"), key=lambda p: p.stat().st_mtime)

    print()
    if args.no_ai:
        print("=" * 20, "2/3 AI 판단: 건너뜀 (--no-ai)", "=" * 20)
    else:
        print("=" * 20, "2/3 AI 판단 (Claude API 비용 발생)", "=" * 20)
        try:
            failed = int(json.loads(result.read_text(encoding="utf-8")).get("lookup_failed") or 0)
        except (OSError, ValueError):
            failed = 0
        if failed:
            print(f"※ 법제처 조회 실패 {failed}건: 대조 결과가 덜 된 상태입니다. 지금 AI 판단을 받으면 덜 된 자료로 받게 되고,")
            print("  조회가 다 된 뒤에는 그 항목을 다시(비용을 또 내고) 받아야 할 수 있습니다. 다시 실행해 실패가 없어진 뒤 받는 것을 권합니다.")
        rc = judge.main([str(result)] + (["--yes"] if args.yes else []) + (["--only", args.only] if args.only else [])
                        + (["--limit", str(args.limit)] if args.limit else []))
        if rc:
            print("AI 판단을 새로 받지 않았습니다. 전에 받아 둔 판단이 있으면 그것까지만 반영합니다.")

    print()
    print("=" * 20, "3/3 엑셀 반영 (무료)", "=" * 20)
    return apply.main([str(src), str(result)] + (["--no-ai"] if args.no_ai else []) + ["--final", args.final])


if __name__ == "__main__":
    sys.exit(main())
