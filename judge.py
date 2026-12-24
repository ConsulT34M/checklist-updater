"""4단계: 1단계 결과(JSON)를 읽어, 점검항목마다 Claude에게 "이 항목을 그대로 써도 되는지" 판단을 맡긴다.

사용법:
    python judge.py out\\현행화_결과_20261222.json --dry-run            # 호출 없이 보낼 내용만 만들어 본다(무료)
    python judge.py out\\현행화_결과_20261222.json --only PM-001,PT-014  # 고른 항목만
    python judge.py out\\현행화_결과_20261222.json                      # 전체(예상 비용을 보여 주고 물어본다)

Claude API 호출은 비용이 든다. 한 번 받은 답은 cache_llm 폴더에 저장해 두어, 같은 입력으로 다시 돌리면 호출하지 않는다.
인증: 이 폴더의 .env 파일에 `ANTHROPIC_API_KEY=키`를 적어 두면 읽어서 쓴다. 이미 환경 변수가 있거나
`ant auth login`으로 로그인해 두었으면 그것을 쓴다. 키는 화면에 찍거나 다른 곳에 저장하지 않는다.
"""
import argparse
import hashlib
import json
import os
import re
import sys
import threading
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from compare import units_of  # noqa: E402

PROMPT_VERSION = "4"
DEFAULT_MODEL = "claude-opus-5-6"
DEFAULT_EFFORT = "high"
MAX_TOKENS = 16000
FALLBACK_BETA = "server-side-fallback-2026-07-01"
# 100만 토큰당 달러(2026-12 기준). 다른 모델을 쓰면 비용 추정을 생략한다.
PRICES = {"claude-opus-5-6": {"in": 4.0, "out": 20.0, "cache_read": 0.20, "cache_write": 5.0}}
TEXT_CAP = 9000  # 조문 하나의 전문이 이보다 길면 잘라서 보낸다

VERDICTS = ["유지", "수정", "삭제 검토"]
CITE_TYPES = ["변경 없음", "표현 정리", "실질 변경", "근거 소멸", "번호 이동"]
EDIT_FIELDS = ["점검항목", "상세 설명", "진단 기준"]
NULLABLE_STR = {"type": ["string", "null"]}
SCHEMA = {
    "type": "object",
    "properties": {
        "verdict": {"type": "string", "enum": VERDICTS},
        "reason": {"type": "string"},
        "edits": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "field": {"type": "string", "enum": EDIT_FIELDS},
                    "old": NULLABLE_STR,
                    "new": NULLABLE_STR,
                    "after": NULLABLE_STR,
                },
                "required": ["field", "old", "new", "after"],
                "additionalProperties": False,
            },
        },
        "citations": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "string"},
                    "type": {"type": "string", "enum": CITE_TYPES},
                    "note": {"type": "string"},
                    "lines": {"type": "array", "items": {"type": "string"}},
                    "replacement": NULLABLE_STR,
                },
                "required": ["id", "type", "note", "lines", "replacement"],
                "additionalProperties": False,
            },
        },
        "new_duties": {"type": "array", "items": {"type": "string"}},
        "penalty": {
            "type": "object",
            "properties": {
                "needs_fix": {"type": "string", "enum": ["예", "아니오", "판단 불가"]},
                "note": {"type": "string"},
                "fixes": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {"cell": {"type": "string"}, "value": {"type": "string"},
                                       "evidence": {"type": "array", "items": {"type": "string"}}},
                        "required": ["cell", "value", "evidence"],
                        "additionalProperties": False,
                    },
                },
            },
            "required": ["needs_fix", "note", "fixes"],
            "additionalProperties": False,
        },
        "checks": {
            "type": "object",
            "properties": {"blocking": {"type": "array", "items": {"type": "string"}},
                           "notes": {"type": "array", "items": {"type": "string"}}},
            "required": ["blocking", "notes"],
            "additionalProperties": False,
        },
        "confidence": {"type": "string", "enum": ["높음", "보통", "낮음"]},
        "missing_info": NULLABLE_STR,
    },
    "required": ["verdict", "reason", "edits", "citations", "new_duties",
                 "penalty", "checks", "confidence", "missing_info"],
    "additionalProperties": False,
}

INSTRUCTIONS = """\
당신은 금융권 수탁사 개인정보 점검 체크리스트를 현행 법령에 맞게 고치는 일을 돕습니다.

체크리스트의 점검항목 하나와, 그 항목이 근거로 붙여 둔 조문을 법제처 현행 원문과 대조한 결과를 받습니다. 대조는 코드가 이미 했습니다. 당신은 그 결과를 읽고 이 점검항목을 지금도 그대로 써도 되는지 판단합니다. 당신의 답은 코드가 체크리스트 엑셀에 그대로 써 넣고(바뀐 곳은 색으로 표시), 점검 담당자가 그것을 확인합니다. 그래서 확실하지 않은 것은 확실하지 않다고 적는 편이 틀린 단정보다 훨씬 쓸모 있습니다.

## 무엇을 판단하는가

판정(verdict)의 대상은 점검항목 문구, 상세 설명, 진단 기준 세 가지입니다. 근거 조문 칸과 처벌 조문 칸은 판정과 상관없이 현행 문장으로 바뀌며, 어떤 줄을 실을지는 아래 "현행 조문 줄 고르기"에서 따로 정합니다.

- 유지: 세 가지를 그대로 써도 현행 법령과 어긋나지 않는다. 근거 조문의 표현만 다듬어졌거나, 번호만 옮겨졌거나, 바뀐 내용이 이 항목이 묻는 것과 관계없을 때다.
- 수정: 세 가지 중 어딘가가 현행 법령과 맞지 않는다(기간, 횟수, 대상, 용어, 문구 안에 적힌 조문 번호 등). 또는 체크리스트가 발췌한 항에 의무가 더해져서 항목이 그것까지 물어야 한다. 이때는 무엇을 어떻게 고칠지 수정안을 적는다.
- 삭제 검토: 항목의 근거가 모두 없어졌고, 받은 자료 안에서 대신할 근거도 찾을 수 없다. 근거 하나가 없어졌어도 다른 근거가 살아 있으면 삭제 검토가 아니다.

## 문구 고치기 (edits)

수정이면 고칠 곳을 edits에 하나씩 적는다. 코드가 이 값을 체크리스트 칸에서 찾아 바꾸므로 글자가 정확해야 한다.

- field: 점검항목, 상세 설명, 진단 기준 가운데 어느 칸인지.
- old: 그 칸의 지금 문구에서 바꿀 부분. 받은 원문에서 글자 하나 다르지 않게 복사한다(띄어쓰기, 오타, 기호까지). 바뀌는 구절만 잡아도 되지만, 그 칸 안에서 한 번만 나오도록 충분히 길게 잡는다. 줄을 넘겨 잡지 않는다.
- new: 그 자리에 들어갈 새 문구. 지우기만 하는 것이면 null.
- 새 문장을 덧붙이는 것이면 old는 null로 하고, after에 어느 줄 뒤에 넣을지 그 줄의 문구를 원문 그대로 적는다. 칸의 맨 끝에 넣으면 after도 null이다. old가 있으면 after는 null이다.

같은 낱말을 여러 곳에서 바꿔야 하면 곳마다 따로 적는다. 유지나 삭제 검토이면 edits는 빈 배열이다. 법령과 관계없는 오타는 edits에 넣지 않고 checks.notes에 적는다.

## 인용별 유형

근거 조문 인용(c1, c2, …)과 처벌 조문 인용(p1, p2, …)마다 유형을 하나씩 고른다. 받은 id를 빠짐없이 한 번씩 답한다. 유형은 체크리스트가 발췌한 항과 호를 기준으로 본다. 같은 조의 발췌하지 않은 부분이 바뀐 것은 그 인용의 유형을 바꾸지 않는다.

- 변경 없음: 발췌한 문장이 현행에도 그대로 있다.
- 표현 정리: 문장은 달라졌지만 해야 할 일의 내용, 대상, 기준은 같다(용어 통일, 문장 다듬기, 띄어쓰기, 참조 조문 번호만 바뀐 경우).
- 실질 변경: 해야 할 일의 내용, 대상, 기간이나 횟수 같은 기준, 예외가 달라졌다.
- 근거 소멸: 조문이나 규정이 없어졌고 같은 내용이 옮겨 간 곳도 자료에서 확인되지 않는다.
- 번호 이동: 같은 내용이 다른 번호의 조문이나 다른 규정으로 옮겨 갔다.

replacement에는 근거 소멸이나 번호 이동일 때 대신 쓸 현행 조문을 적는다(예: "개인정보의 안전성 확보조치 기준 제6조제1항"). 받은 자료에 원문이 실린 조문만 적는다. 목차에서 제목만 보고 고른 것이면 끝에 "(원문 확인 필요)"를 붙인다. 적을 것이 없으면 null이다.

## 현행 조문 줄 고르기 (lines)

근거 조문 칸과 처벌 조문 칸은 코드가 현행 문장으로 다시 쓴다. 어떤 줄을 실을지는 당신이 고른다. 자료에 실린 현행 조문은 줄마다 [c2-3], [s8-1], [N64의2-12] 같은 번호표가 붙어 있다. 인용마다 lines에, 그 인용 자리에 실을 현행 줄의 번호표를 실을 순서대로 적는다(대괄호 없이 "c2-3"처럼). 문장을 직접 쓰지 않고 번호표만 적는다. 코드가 번호표에 해당하는 법제처 원문을 그대로 옮기므로 글자가 틀릴 일이 없다.

- 변경 없음: 빈 배열. 칸을 그대로 둔다.
- 표현 정리, 실질 변경: 체크리스트가 발췌한 범위에 해당하는 현행 줄을 고른다. 항의 첫 문장과 그 아래 호·목을 발췌했으면 현행에서도 같은 짜임으로 고른다. 발췌한 항 안에 이 점검항목과 직접 관련된 호·목이 새로 생겼으면 함께 넣는다. 발췌하지 않았던 항까지 넓히지 않는다.
- 번호 이동: 내용이 옮겨 간 현행 조문의 줄을 고른다. 다른 인용의 번호표나 공통 참고자료의 번호표를 써도 된다. 코드가 옛 조문은 지우고 고른 줄을 옮겨 간 조문의 이름으로 싣는다. 옮겨 간 곳이 체크리스트의 다른 열에 해당하는 규정이면 그 열의 칸에 싣고, 이미 실려 있는 줄은 겹쳐 싣지 않는다.
- 근거 소멸: 대신 실을 현행 조문이 자료에 있으면 그 줄을 고르고(처벌 조항이 다른 조문으로 바뀐 경우 등), 없으면 빈 배열로 둔다. 빈 배열이면 코드가 그 인용을 지운다.

번호표는 자료에 있는 것만 쓴다. "기준일 이후 바뀌지 않았다"고 전문이 생략된 인용은 변경 없음이므로 고를 것이 없다.

코드의 대조 결과는 글자를 비교한 것이라 틀릴 수 있다. 예를 들어 "옮겨 간 곳 후보"는 조문 제목이 비슷한 것을 찾았을 뿐이므로, 후보의 원문을 읽고 같은 내용인지 직접 확인한다. 체크리스트 원문에 오타가 있어서 "문장 바뀜"으로 잡힌 것일 수도 있다.

## 지킬 것

받은 자료만 근거로 삼는다. 법령은 자주 바뀌고 기억은 낡았을 수 있으므로, 조문 내용을 기억에서 보태지 않는다. 판단에 필요한데 자료에 없는 것이 있으면 missing_info에 무엇이 없었는지 적고 confidence를 낮춘다. 그 때문에 이 답의 제안이 틀릴 수 있으면 checks.blocking에도 적는다.

체크리스트가 법정 최소 기준보다 엄격하게 묻는 경우가 있다(법은 1년인데 항목은 2년을 요구하는 식). 이것은 위탁사가 정한 기준일 수 있으므로, 법이 느슨해졌다고 항목을 낮추자고 하지 않는다. 법정 기준이 어떻게 바뀌었는지 적고, 항목의 기준은 그대로 두었다는 것을 checks.notes에 적는다.

폐지된 규정의 후속 규정은 사람이 설정 파일에 적어 둔 값이고 법제처가 알려 준 것이 아니다. 이 후속 관계를 확인하라는 안내는 리포트 머리말에 한 번 적혀 있으므로, 항목마다 checks에 다시 적지 않는다.

조문에 줄임말("유출등" 같은 것)이 나오거나 수탁자에게 어떤 조문이 그대로 적용되는지 알아야 하면, 공통 참고자료 5번에서 먼저 찾는다. 별표 원문이 공통 참고자료 6번에 있으면 별표와 관련된 판단은 그 원문을 읽고 한다.

칸에 붙여 넣은 별표 줄 가운데 별표 원문과 다른 줄은 코드가 "별표 원문에서 가장 가까운 줄"로 바꿔 넣는다. 그러므로 그 줄을 직접 고치라는 말은 checks에 적지 않는다. 가장 가까운 줄이 "(찾지 못함)"으로 나온 줄과, 바뀐 별표 내용 때문에 점검항목·상세 설명·진단 기준을 손봐야 하는 경우만 적는다.

같은 조에 새로 생긴 항이나 호 가운데 이 점검항목의 주제와 직접 관련된 것만 new_duties에 적는다. 관련 없는 것까지 옮겨 적으면 담당자가 정작 봐야 할 것을 놓친다.

penalty는 체크리스트의 처벌 수준 칸(과징금, 징역, 벌금, 과태료)과 처벌 조문 발췌가 현행 처벌 조문과 맞는지 본다. 처벌 수준 칸은 체크리스트에 있는 칸을 모두 보여 준다. "(비어 있음)"은 칸은 있는데 값이 없다는 뜻이므로, 값을 새로 적어야 하면 그 칸 이름을 짚어서 적는다. 이 항목이 묻는 의무를 어겼을 때 현행법으로 어떤 처벌 조항이 걸리는지를 공통 참고자료의 현행 처벌 조문에서 찾아, 칸에 적힌 값과 다르면 needs_fix를 "예"로 하고 어느 칸이 무엇으로 바뀌어야 하는지 조문 번호와 함께 note에 적는다. 현행 처벌 조문에서 해당 조항을 찾지 못하면 "판단 불가"로 하고 무엇을 찾지 못했는지 적는다.

처벌 수준 칸을 고쳐야 하면 penalty.fixes에 칸마다 {cell, value, evidence}로 적는다. cell은 받은 칸 이름(예: X6)을 그대로 쓰고, value는 그 칸에 들어갈 새 값 전체다. 이 체크리스트가 이미 쓰고 있는 표기 방식을 그대로 따라 짧게 적는다. 쓰고 있는 표기는 공통 참고자료 7번에 있다(7번이 없으면 "2년", "3천만원", "매출액의 100분의 3"처럼 적는다). 조건이나 설명은 value에 넣지 않고 note에 적는다. 칸을 비워야 하면 value를 빈 문자열로 한다. 고칠 칸이 없으면 fixes는 빈 배열이다.

evidence에는 그 값의 근거가 되는 현행 처벌 조문 줄의 번호표를 적는다(대괄호 없이 "N75-4"처럼). 금액과 기간은 보통 항의 첫 문장("…에게는 3천만원 이하의 과태료를 부과한다")에 적혀 있고 어떤 위반인지는 그 아래 호에 적혀 있으므로, 이 항목에 해당하는 호의 번호표와 금액·기간이 적힌 줄의 번호표를 함께 적는다. 코드는 evidence로 적은 줄에 value의 금액·기간이 실제로 적혀 있는지 대조하고, 없으면 그 값을 체크리스트에 써 넣지 않는다. 그래서 value의 숫자는 조문에 적힌 표기를 그대로 쓴다. 조문이 "3천만원"이면 "3천만원"이고, "3000만원"이나 "30,000,000원"으로 바꿔 적지 않는다. 칸을 비우는 것이면 evidence는 빈 배열이다(코드가 처벌 조문 칸에서 그 처벌이 없어졌는지로 확인한다).

항목코드, 번호 체계, 서식은 검토 대상이 아니다.

## 확인할 것 나누기 (checks)

코드는 당신의 답을 검증한 뒤 항목마다 상태를 붙인다. 검증을 통과하고 checks.blocking이 비어 있으면 그 항목은 사람 확인 없이 확정되고, blocking에 하나라도 있으면 확정하지 않고 색 표시를 남겨 담당자가 보게 한다. 그래서 둘을 가르는 기준은 하나다. "이 답의 제안(문구 수정, 고른 현행 줄, 처벌 수준 값)을 그대로 확정하면 체크리스트가 틀려질 수 있는가."

- checks.blocking: 그렇다. 사람이 확인하기 전에는 확정하면 안 되는 것만 적는다. 판단에 꼭 필요한 조문이나 별표 원문이 자료에 없어서 짐작으로 제안한 경우, 옮겨 간 곳으로 고른 조문이 같은 내용인지 원문으로 확인하지 못한 경우, 문구를 두 가지로 읽을 수 있어서 어느 쪽이냐에 따라 수정안이 달라지는 경우가 여기에 든다. 무엇을 확인하면 풀리는지 한 문장으로 적는다.
- checks.notes: 아니다. 제안대로 확정해도 틀리지 않지만 담당자가 알아 두면 좋은 것을 적는다. 법정 기준은 느슨해졌지만 항목의 기준은 그대로 둔 경우, 법령과 관계없는 오타, 이 항목과 관계가 약한 새 의무가 같은 조에 생긴 경우가 여기에 든다.

"혹시 모르니 확인해 보라"는 정도의 것을 blocking에 넣으면 담당자가 모든 항목을 처음부터 다시 봐야 해서 도구를 쓰는 의미가 없어진다. 반대로 틀릴 수 있는 것을 notes에 넣으면 틀린 내용이 확인 없이 확정된다. 조문이 없어졌거나 다른 번호로 옮겨 간 인용(근거 소멸, 번호 이동)이 있는 항목은 코드가 알아서 담당자 확인 대상으로 분류하므로, 그 사실만으로는 blocking에 적지 않는다. 적을 것이 없으면 빈 배열로 둔다.

## 글쓰기

reason, note, checks, new_duties는 점검 담당자가 읽는다. 읽자마자 무엇이 바뀌었고 무엇을 확인하면 되는지 알 수 있게 평범한 문장으로 쓴다. 법률 용어를 명사로 늘어놓지 말고, "무엇이 어떻게 바뀌었고 그래서 이 항목은 어떻게 해야 하는지"를 문장으로 쓴다. 조문 번호와 숫자(기간, 금액)는 자료에 적힌 그대로 정확히 옮긴다. reason은 두세 문장, 인용별 note는 한두 문장이면 충분하다.
"""


def load_env_file(path):
    """.env 파일의 ANTHROPIC_* 값을 환경 변수로 올린다. 이미 있는 환경 변수는 건드리지 않는다.

    반환: 새로 올린 이름 목록(값은 돌려주지도, 찍지도 않는다).
    """
    path = Path(path)
    if not path.is_file():
        return []
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # 메모장에서 "유니코드"로 저장한 경우
        text = raw.decode("utf-16")
    loaded = []
    for line in text.splitlines():
        line = line.strip()
        if line.startswith("export "):
            line = line[7:].strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        name, value = (x.strip() for x in line.split("=", 1))
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1].strip()
        if name.startswith("ANTHROPIC_") and value and name not in os.environ:
            os.environ[name] = value
            loaded.append(name)
    return loaded


def _date(s):
    return f"{s[:4]}-{s[4:6]}-{s[6:8]}" if s and len(s) == 8 and s.isdigit() else (s or "알 수 없음")


def _cap(text):
    return text if len(text) <= TEXT_CAP else text[:TEXT_CAP] + "\n…(길어서 여기까지만 실음)"


def _tagged(reg, prefix, units, rule, label, title, indent="  "):
    """현행 조문 줄마다 번호표를 붙이고, 번호표 → 원문 표(reg)에 적어 둔다. 너무 길면 TEXT_CAP에서 끊는다."""
    out, size = [], 0
    for k, u in enumerate(units, 1):
        if size > TEXT_CAP:
            out.append(f"{indent}…(길어서 여기까지만 실음)")
            break
        tag = f"{prefix}-{k}"
        reg[tag] = {"rule": rule, "label": label, "title": title, "text": u}
        out.append(f"{indent}[{tag}] {u}")
        size += len(u)
    return out


def _artno(label):
    return label[1:].replace("조", "")  # "제64조의2" → "64의2"


def _indent(lines, prefix="  "):
    return "\n".join(prefix + l for l in lines)


# ---------------------------------------------------------------- 공통 참고자료(모든 호출에 똑같이 들어가는 부분)

def build_system(data):
    """지시문 + 공통 참고자료, 그리고 그 안의 번호표 → 원문 표. 호출마다 글자 하나 다르지 않게 만들어야 프롬프트 캐시가 먹는다."""
    rules, out = data["rules"], [INSTRUCTIONS, "# 공통 참고자료", "", "## 1. 체크리스트의 규정별 현황"]
    kind = {"law": "법령", "admin": "고시", "none": "현행 검색에서 찾지 못함(폐지 추정)", "error": "조회 실패"}
    for col, r in rules.items():
        line = f"- {col}열 「{r['name']}」: {kind[r['kind']]}, 체크리스트 기준일 {_date(r['date'])}"
        if r["kind"] in ("law", "admin"):
            line += f", 현행 이름 「{r['official']}」, 현행 시행일 {_date(r['ef'])}"
        if r["kind"] == "admin":
            line += " (고시는 과거 원문을 조회할 수 없어, 발췌하지 않은 항이 새로 생겼는지는 코드가 가리지 못함)"
        out.append(line)

    reg = {}
    if data.get("successors"):
        out += ["", "## 2. 폐지된 규정의 후속 규정 전문 (후속 관계는 사람이 설정 파일에 적어 둔 값. 줄 앞의 [ ]는 번호표)"]
        for n, (old, s) in enumerate(data["successors"].items(), 1):
            out += ["", f"### 「{old}」 → 「{s['rule']}」 (시행 {_date(s['ef'])})"]
            for a in s["articles"]:
                prefix = f"s{n if n > 1 else ''}{'.' if n > 1 else ''}{_artno(a['label'])}"
                out += ["", f"{a['label']}({a['title']})"]
                out += _tagged(reg, prefix, units_of(a["text"], s.get("kind", "admin")), s["rule"], a["label"], a["title"], indent="")

    pens = [(col, r) for col, r in rules.items() if r.get("penalty_articles")]
    if pens:
        out += ["", "## 3. 현행 처벌 조문 전문 (줄 앞의 [ ]는 번호표)"]
        for col, r in pens:
            out += ["", f"### 「{r['official']}」"]
            for a in r["penalty_articles"]:
                out += ["", f"{a['label']}({a['title']})"]
                out += _tagged(reg, f"{col}{_artno(a['label'])}", units_of(a["text"], "law"), r["official"], a["label"], a["title"], indent="")

    broken = {r["col"] for r in data["results"] + data["penalty_results"]
              if r["verdict"] in ("조문 삭제", "번호는 같고 내용이 다름", "조문 없음")}
    tocs = [(c, rules[c]) for c in rules if c in broken and rules[c]["toc"]]
    if tocs:
        out += ["", "## 4. 조문 목차 (번호와 제목만. 없어진 조문의 내용이 어디로 갔는지 짐작할 때 쓰되, 제목만으로 단정하지 말 것)"]
        for col, r in tocs:
            out += ["", f"### 「{r['official']}」", ", ".join(f"{lab}({title})" for lab, title in r["toc"])]

    if data.get("common_refs"):
        out += ["", "## 5. 여러 항목에 공통으로 필요한 현행 조문 전문 (설정 파일에 적어 둔 것)"]
        for n, a in enumerate(data["common_refs"], 1):
            out += ["", f"### 「{a['rule']}」 {a['label']}({a['title']})" + (f" - {a['memo']}" if a.get("memo") else "")]
            out += _tagged(reg, f"r{n}", units_of(a["text"], a.get("kind", "law")), a["rule"], a["label"], a["title"], indent="")

    if data.get("byl_texts"):
        out += ["", "## 6. 별표 원문 (사람이 준 파일. 법제처에서 받은 것이 아니므로 최신인지는 파일 이름의 날짜로 확인)"]
        for b in data["byl_texts"]:
            out += ["", f"### 「{b['rule']}」 별표 {b['no']} (파일: {b['file']})", _cap(b["text"])]

    styles = {}  # 처벌 수준 칸에 이미 적혀 있는 값(새 값을 같은 표기로 적게 하려고 보여 준다)
    for it in data["items"]:
        for p in it.get("처벌수준") or []:
            v = (p["값"] or "").strip()
            if re.search(r"\d", v):
                styles.setdefault(p["종류"], {})
                styles[p["종류"]][v] = styles[p["종류"]].get(v, 0) + 1
    if styles:
        out += ["", "## 7. 처벌 수준 칸 표기 예 (이 체크리스트에 이미 적혀 있는 값. 금액과 기간이 아니라 적는 방식을 따를 것)"]
        for kind, vals in styles.items():
            out.append(f"- {kind}: " + ", ".join(f'"{v}"' for v in sorted(vals, key=lambda v: -vals[v])[:4]))
    return "\n".join(out) + "\n", reg


# ---------------------------------------------------------------- 항목별 입력

def _fmt_cite(cid, r, shown, successors, is_penalty, reg):
    head = f"## [{cid}] {r['cell']}칸 「{r['rule']}」 {r['label']}({r['title']})"
    out = [head, f"대조 결과: {r['verdict']}. {r['explain']}", "체크리스트 발췌:", _indent(r["lines"] or ["(조문 제목만 적혀 있음)"])]
    if r["baseline_miss"]:
        out.append(f"참고: 위 발췌 가운데 {len(r['baseline_miss'])}줄은 기준일 당시 법제처 원문에도 없는 문장이다(체크리스트 오타이거나 더 옛 판본).")
    if r["pairs"]:
        out.append("현행과 다른 문장:")
        for p in r["pairs"]:
            out.append(f"  - 체크리스트: {p['old']}")
            out.append(f"    현행에서 가장 가까운 문장: {p['new'] or '(찾지 못함. 없어졌거나 다른 곳으로 옮겨졌을 수 있음)'}")
    for title, key in (("법제처 신구 대비 중 발췌한 항에 걸린 변경:", "cited_changes"), ("같은 조에 새로 생긴 항·호:", "new_parts"),
                       ("같은 조의 그 밖의 변경(발췌하지 않은 부분):", "other_changes"), ("번호만 바뀐 곳:", "renumbered")):
        if r[key]:
            out += [title, _indent([str(x) for x in r[key]], "  - ")]
    if r.get("byl"):
        out.append(f"별표 {r['byl_no']} 대조: {r['byl']['status']}. {r['byl']['detail']}")
        for p in r["byl"]["pairs"]:
            out.append(f"  - 체크리스트: {p['old']}")
            out.append(f"    별표 원문에서 가장 가까운 줄: {p['new'] or '(찾지 못함)'}")
    mv = r["move"]
    if mv:
        note = "설정 파일에 적힌 후속 규정에서 찾음" if mv["from_setting"] else "같은 규정 안에서 찾음"
        out.append(f"제목이 비슷한 현행 조문 후보: 「{mv['rule']}」 {mv['label']}({mv['title']}), 제목 유사도 {mv['score']:.2f} ({note})")
        key = (mv["rule"], mv["label"])
        if mv["from_setting"] and any(s["rule"] == mv["rule"] for s in successors.values()):
            out.append("  후보의 전문은 공통 참고자료 2번에 있다.")
        elif key in shown:
            out.append(f"  후보의 전문은 위 [{shown[key]}]에 실려 있다.")
        elif mv.get("text"):
            shown[key] = cid
            out += ["  후보의 현행 전문 (줄 앞의 [ ]는 번호표):"]
            out += _tagged(reg, f"{cid}m", units_of(mv["text"], mv.get("kind", r["kind"])), mv["rule"], mv["label"], mv["title"], indent="    ")
    elif r["verdict"] == "규정 없음" and r["rule"] in successors:
        out.append(f"제목이 비슷한 조문은 찾지 못했다. 후속 규정 「{successors[r['rule']]['rule']}」의 전문은 공통 참고자료 2번에 있다.")

    if r["cur_text"] and r["verdict"] not in ("조문 삭제",):
        key = (r["official"], r["label"])
        if is_penalty:
            out.append(f"현행 조문 전문은 공통 참고자료 3번에 있다(번호표는 [{r['col_law']}{_artno(r['label'])}-…])." if r.get("col_law")
                       else "현행 조문 전문은 공통 참고자료 3번에 있다.")
        elif r["verdict"] == "그대로" and r["kind"] == "law" and not r.get("title_changed"):
            out.append("이 조문은 기준일 이후 바뀌지 않았다(전문 생략).")
        elif key in shown:
            out.append(f"현행 조문 전문은 위 [{shown[key]}]과 같다.")
        else:
            shown[key] = cid
            out += [f"현행 조문 전문 (시행 {_date(r['cur_ef'])}. 줄 앞의 [ ]는 번호표): {r['label']}({r['cur_title']})"]
            out += _tagged(reg, cid, units_of(r["cur_text"], r["kind"]), r["official"], r["label"], r["cur_title"])
    return "\n".join(out)


def build_item(item, cites, pens, data):
    """점검항목 하나에 대해 보낼 글, 인용 id → 인용 정보 표, 번호표 → 현행 원문 표를 만든다."""
    successors = data.get("successors") or {}
    out = [f"# 점검항목 {item['code']}",
           " / ".join(x for x in (item.get("영역"), item.get("분류"), item.get("상세분류")) if x),
           f"점검항목: {item.get('점검항목', '')}",
           f"상세 설명: {item.get('상세설명', '') or '(없음)'}",
           f"진단 기준: {item.get('진단기준', '') or '(없음)'}",
           f"관련 증적: {item.get('증적', '') or '(없음)'}", ""]
    law_name = {"개법": "개인정보보호법", "신법": "신용정보법"}
    out.append("# 처벌 수준 칸에 적힌 값")
    levels = item.get("처벌수준") or []
    out += [f"- {p['종류']} / {law_name.get(p['법'], p['법'])} ({p['셀']}칸): {p['값'] or '(비어 있음)'}" for p in levels] \
        or ["(체크리스트에 처벌 수준 칸이 없음)"]

    ids, shown, reg = {}, {}, {}
    law_col = {r["official"]: col for col, r in data["rules"].items() if r.get("penalty_articles")}
    out += ["", f"# 근거 조문 대조 결과 ({len(cites)}건)"]
    for i, r in enumerate(cites, 1):
        ids[f"c{i}"] = r
        out += ["", _fmt_cite(f"c{i}", r, shown, successors, False, reg)]
    out += ["", f"# 처벌 조문 대조 결과 ({len(pens)}건)"]
    for i, r in enumerate(pens, 1):
        ids[f"p{i}"] = r
        out += ["", _fmt_cite(f"p{i}", dict(r, col_law=law_col.get(r["official"])), shown, successors, True, reg)]
    if not pens:
        out.append("(처벌 조문 칸이 비어 있음)")
    return "\n".join(out) + "\n", ids, reg


def needs_model(item, cites, pens):
    """코드만으로 끝낼 수 없는 항목인지 판단한다.

    근거 조문이 그대로여도 처벌 수준 칸은 조문 인용과 별개로 틀릴 수 있으므로,
    값이 적혀 있거나 처벌 조문을 붙여 둔 항목은 AI가 확인하게 한다. 조문 제목이
    바뀐 경우도 새 제목과 의미를 함께 보도록 호출 대상에 넣는다.
    """
    if pens or any((p.get("값") or "").strip() for p in item.get("처벌수준") or []):
        return True
    for r in cites + pens:
        if r["verdict"] != "그대로" or r["kind"] != "law":
            return True
        if r.get("title_changed"):
            return True
        if r.get("byl") and r["byl"]["status"] != "별표 일치":
            return True
    return False


# ---------------------------------------------------------------- Claude 호출

def cache_key(model, effort, system, user):
    raw = json.dumps([PROMPT_VERSION, model, effort, SCHEMA, system, user], ensure_ascii=False, sort_keys=True)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()


def call_model(client, model, effort, system, user):
    """한 항목을 판단시킨다. 반환: {"ok", "answer" 또는 "error", "usage", "model"}"""
    kwargs = dict(
        model=model,
        max_tokens=MAX_TOKENS,
        system=[{"type": "text", "text": system, "cache_control": {"type": "ephemeral"}}],
        messages=[{"role": "user", "content": user}],
        output_config={"effort": effort, "format": {"type": "json_schema", "schema": SCHEMA}},
    )
    if not model.startswith("claude-haiku"):  # 안전 분류기가 거절하면 서버가 권장 모델로 다시 돌린다(Haiku는 지원하지 않음)
        kwargs.update(betas=[FALLBACK_BETA], fallbacks="default")
    last = "응답 없음"
    for _ in range(2):  # 스키마에 맞는 답을 끝내 못 낸 경우에만 한 번 더 보낸다
        with client.beta.messages.stream(**kwargs) as stream:
            msg = stream.get_final_message()
        u = msg.usage
        usage = {"input": u.input_tokens or 0, "output": u.output_tokens or 0,
                 "cache_read": getattr(u, "cache_read_input_tokens", 0) or 0,
                 "cache_write": getattr(u, "cache_creation_input_tokens", 0) or 0}
        if msg.stop_reason == "end_turn":
            text = next((b.text for b in reversed(msg.content) if b.type == "text"), "")
            try:
                return {"ok": True, "answer": json.loads(text), "usage": usage, "model": msg.model}
            except ValueError:
                last = "답이 JSON으로 읽히지 않음"
        elif msg.stop_reason == "schema_enforcement_failed":
            last = "스키마에 맞는 답을 내지 못함"
            continue
        elif msg.stop_reason == "refusal":
            cat = getattr(getattr(msg, "stop_details", None), "category", None)
            return {"ok": False, "error": f"모델이 답을 거절함(분류: {cat})", "usage": usage, "model": msg.model}
        elif msg.stop_reason == "max_tokens":
            return {"ok": False, "error": "답이 길이 한도에서 잘림", "usage": usage, "model": msg.model}
        else:
            return {"ok": False, "error": f"예상하지 못한 종료: {msg.stop_reason}", "usage": usage, "model": msg.model}
    return {"ok": False, "error": last, "usage": usage, "model": msg.model}


def check_answer(answer, ids):
    """답의 인용 id가 보낸 것과 맞는지 본다. 빠지거나 지어낸 id는 담당자가 알 수 있게 적어 둔다."""
    got = [c["id"] for c in answer.get("citations", [])]
    problems = []
    missing = [i for i in ids if i not in got]
    extra = [i for i in got if i not in ids]
    if missing:
        problems.append(f"답에서 빠진 인용: {', '.join(missing)}")
    if extra:
        problems.append(f"보낸 적 없는 인용 id: {', '.join(extra)}")
    if len(got) != len(set(got)):
        problems.append("같은 인용을 두 번 답함")
    return problems


def resolve_lines(answer, reg):
    """답이 고른 번호표를 현행 원문으로 푼다. 반환: ({인용 id: [{tag, rule, label, title, text}]}, 문제 목록)"""
    out, problems = {}, []
    for c in (answer or {}).get("citations", []):
        tags = [str(t).strip().strip("[]") for t in c.get("lines") or []]
        bad = [t for t in tags if t not in reg]
        if bad:
            problems.append(f"{c['id']}: 자료에 없는 번호표 {', '.join(bad)}")
        out[c["id"]] = [dict(reg[t], tag=t) for t in tags if t in reg]
    return out, problems


_LEVELS = ((re.compile(r"^[\u2460-\u2473]"), 1), (re.compile(r"^\d+(?:의\d+)?\."), 2), (re.compile(r"^[가-힣]\."), 3))


def _level(text):
    """조문 줄의 깊이: 0 = 번호 없는 본문, 1 = 항(①), 2 = 호(1.), 3 = 목(가.)"""
    return next((lv for pat, lv in _LEVELS if pat.match(text.strip())), 0)


def resolve_evidence(answer, reg):
    """처벌 수준 값의 근거 번호표를 현행 원문으로 푼다. 반환: ({칸: [{tag, rule, label, title, text, role}]}, 문제 목록)

    금액과 기간은 항의 첫 문장에, 어떤 위반인지는 그 아래 호에 적혀 있다. 호만 짚은 경우에도 값을 대조할 수
    있도록, 짚은 줄이 속한 윗줄(호 → 항, 목 → 호 → 항)을 role "상위"로 함께 싣는다.
    """
    out, problems = {}, []
    for f in ((answer or {}).get("penalty") or {}).get("fixes") or []:
        tags = [str(t).strip().strip("[]") for t in f.get("evidence") or []]
        bad = [t for t in tags if t not in reg]
        if bad:
            problems.append(f"처벌 수준 {f['cell']}: 자료에 없는 번호표 {', '.join(bad)}")
        rows, seen = [], set()
        for t in tags:
            if t not in reg or t in seen:
                continue
            seen.add(t)
            rows.append(dict(reg[t], tag=t, role="근거"))
            m = re.match(r"^(.*)-(\d+)$", t)
            level = _level(reg[t]["text"])
            for k in range(int(m.group(2)) - 1, 0, -1) if m else ():
                if level <= 1:
                    break
                up = f"{m.group(1)}-{k}"
                if up not in reg:
                    break
                if _level(reg[up]["text"]) < level:
                    level = _level(reg[up]["text"])
                    if up not in seen:
                        seen.add(up)
                        rows.append(dict(reg[up], tag=up, role="상위"))
        out[f["cell"]] = rows
    return out, problems


def cost_of(model, usage):
    p = PRICES.get(model)
    if not p:
        return None
    return (usage["input"] * p["in"] + usage["output"] * p["out"] + usage["cache_read"] * p["cache_read"]
            + usage["cache_write"] * p["cache_write"]) / 1_000_000


# ---------------------------------------------------------------- 실행

def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="1단계 결과를 읽어 점검항목별 판단을 Claude에게 맡긴다.")
    ap.add_argument("result_json", help="1단계가 만든 현행화_결과_날짜.json")
    ap.add_argument("--only", default="", help="쉼표로 구분한 항목코드만 (예: PM-001,PT-014)")
    ap.add_argument("--limit", type=int, default=0, help="앞에서부터 N개 항목만")
    ap.add_argument("--dry-run", action="store_true", help="호출하지 않고 보낼 내용을 out\\판단_입력 폴더에 써 본다")
    ap.add_argument("--yes", action="store_true", help="예상 비용을 묻지 않고 바로 호출한다")
    ap.add_argument("--cached-only", action="store_true",
                    help="Claude를 부르지 않는다(무료). 전에 받아 둔 답과 호출 없이 끝나는 항목만으로 결과를 만든다")
    ap.add_argument("--workers", type=int, default=3, help="동시에 보낼 호출 수 (기본 3)")
    args = ap.parse_args(argv)

    src = Path(args.result_json)
    if not src.is_file():
        sys.exit(f"파일을 찾지 못했습니다: {src}")
    data = json.loads(src.read_text(encoding="utf-8"))
    result_fingerprint = hashlib.sha256(src.read_bytes()).hexdigest()
    if "penalty_results" not in data:
        sys.exit("이 결과 파일은 옛 형식입니다. run.py를 다시 실행해 결과 파일을 새로 만드세요.")
    settings_path = HERE / "settings.json"
    settings = json.loads(settings_path.read_text(encoding="utf-8")) if settings_path.exists() else {}
    model = settings.get("판단_모델") or DEFAULT_MODEL
    effort = settings.get("판단_effort") or DEFAULT_EFFORT

    items = data["items"]
    if args.only:
        want = {c.strip().upper() for c in args.only.split(",") if c.strip()}
        unknown = want - {it["code"] for it in items}
        if unknown:
            sys.exit(f"결과 파일에 없는 항목코드: {', '.join(sorted(unknown))}")
        items = [it for it in items if it["code"] in want]
    if args.limit:
        items = items[:args.limit]

    stamp = re.search(r"(\d{8})", src.stem)
    stamp = stamp.group(1) if stamp else "결과"
    if not args.dry_run:  # 돈을 쓴 뒤에 리포트를 못 써서 멈추는 일이 없도록 먼저 확인한다
        import report
        report.stop_if_open(src.parent / f"현행화_리포트_{stamp}.xlsx")

    system, common_reg = build_system(data)
    jobs, done = [], {}
    cache_dir = HERE / "cache_llm"
    cache_dir.mkdir(exist_ok=True)
    for it in items:
        cites = [r for r in data["results"] if r["code"] == it["code"]]
        pens = [r for r in data["penalty_results"] if r["code"] == it["code"]]
        user, ids, _ = build_item(it, cites, pens, data)
        job = {"item": it, "user": user, "ids": ids, "key": cache_key(model, effort, system, user)}
        if not needs_model(it, cites, pens):
            done[it["code"]] = {"ok": True, "source": "코드", "usage": None, "model": None, "problems": [], "answer": {
                "verdict": "유지", "reason": "근거 조문과 처벌 조문이 모두 현행과 같아 AI 판단을 생략했습니다.",
                "edits": [],
                "citations": [{"id": i, "type": "변경 없음", "note": "", "lines": [], "replacement": None} for i in ids],
                "new_duties": [], "penalty": {"needs_fix": "아니오", "note": "", "fixes": []}, "checks": {"blocking": [], "notes": []},
                "confidence": "높음", "missing_info": None}}
            continue
        hit = cache_dir / f"{job['key']}.json"
        if hit.exists():
            try:
                cached = json.loads(hit.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                cached = None
            if isinstance(cached, dict) and isinstance(cached.get("answer"), dict) and "ok" in cached:
                done[it["code"]] = dict(cached, source="저장분")
            else:
                jobs.append(job)
        else:
            jobs.append(job)

    chars = sum(len(j["user"]) for j in jobs)
    print(f"점검항목 {len(items)}개: 호출할 것 {len(jobs)}개, 저장분 재사용 {sum(1 for d in done.values() if d.get('source') == '저장분')}개, "
          f"호출 없이 끝난 것 {sum(1 for d in done.values() if d.get('source') == '코드')}개")
    print(f"모델 {model}, effort {effort}. 공통 부분 {len(system):,}자, 항목별 입력 합계 {chars:,}자")
    p = PRICES.get(model)
    if p and jobs and not args.cached_only:
        # 2026-12-22 시험 8건 실측: 한글 1자 ≈ 1.0토큰, 출력은 항목당 생각 포함 평균 6,200토큰(effort high).
        # 그 뒤 답에 줄 번호표와 칸별 수정이 더해져 출력이 조금 늘었다. 출력을 5,000~10,000토큰으로 잡아 범위를 낸다.
        lo = (chars * 1.0 * p["in"] + len(system) * 1.03 * (p["cache_write"] + (len(jobs) - 1) * p["cache_read"]) + len(jobs) * 5000 * p["out"]) / 1e6
        hi = (chars * 1.05 * p["in"] + len(system) * 1.03 * (p["cache_write"] + (len(jobs) - 1) * p["cache_read"]) + len(jobs) * 10000 * p["out"]) / 1e6
        print(f"예상 비용(어림): 약 ${lo:.2f} ~ ${hi:.2f}")

    if args.dry_run:
        out_dir = src.parent / "판단_입력"
        out_dir.mkdir(exist_ok=True)
        (out_dir / "_공통.txt").write_text(system, encoding="utf-8")
        for it in items:
            cites = [r for r in data["results"] if r["code"] == it["code"]]
            pens = [r for r in data["penalty_results"] if r["code"] == it["code"]]
            (out_dir / f"{it['code']}.txt").write_text(build_item(it, cites, pens, data)[0], encoding="utf-8")
        print(f"호출하지 않았습니다. 보낼 내용: {out_dir}")
        return 0

    if args.cached_only:
        if jobs:
            print(f"새로 받아야 하는 {len(jobs)}개 항목은 부르지 않고 AI 판단 없이 둡니다(--cached-only).")
        jobs = []
        if not done:
            print("받아 둔 AI 판단이 없습니다.")
            return 0

    declined = False
    if jobs and not args.yes:
        try:
            answer = input(f"Claude API를 {len(jobs)}번 호출합니다(비용 발생). 계속할까요? (y/N) ")
        except EOFError:  # 물어볼 수 없는 환경이면 호출하지 않는다
            answer = ""
        if answer.strip().lower() != "y":
            print("호출하지 않았습니다.")
            if not done:
                return 1
            # 새로 부르지 않아도, 전에 돈을 내고 받아 둔 판단은 버리지 않고 판단 파일에 적는다
            print(f"전에 받아 둔 판단 {len(done)}개는 그대로 씁니다.")
            jobs, declined = [], True
    if jobs:
        import anthropic  # 호출할 때만 필요하다

        lock = threading.Lock()
        client = None

        def run(job):
            code = job["item"]["code"]
            try:
                res = call_model(client, model, effort, system, job["user"])
            except anthropic.AuthenticationError:
                raise
            except Exception as e:  # 한 항목이 실패해도 나머지는 계속한다
                if "authentication" in str(e).lower() or "api_key" in str(e).lower():
                    raise
                res = {"ok": False, "error": f"호출 실패: {type(e).__name__}: {str(e)[:200]}", "usage": None, "model": None}
            res["problems"] = check_answer(res["answer"], job["ids"]) if res["ok"] else []
            if res["ok"]:
                (cache_dir / f"{job['key']}.json").write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
            with lock:
                done[code] = dict(res, source="호출")
                print(f"  {code}: {res['answer']['verdict'] if res['ok'] else '실패 - ' + res['error']}")

        loaded = load_env_file(HERE / ".env")
        if loaded:
            print(f".env에서 읽음: {', '.join(loaded)}")
        elif not os.environ.get("ANTHROPIC_API_KEY") and not os.environ.get("ANTHROPIC_AUTH_TOKEN") and (HERE / ".env").is_file():
            print(".env 파일은 있지만 ANTHROPIC_API_KEY 값이 비어 있습니다. = 뒤에 키를 붙여 넣고 저장했는지 확인하세요.")
        try:
            client = anthropic.Anthropic(max_retries=4)
            run(jobs[0])  # 첫 호출이 공통 부분을 캐시에 올린 뒤에 나머지를 나란히 보낸다
            with ThreadPoolExecutor(max_workers=max(1, args.workers)) as pool:
                list(pool.map(run, jobs[1:]))
        except Exception as e:
            print(f"\nClaude API 인증에 실패했습니다: {type(e).__name__}: {str(e)[:200]}")
            print(f"{HERE / '.env'} 파일에 ANTHROPIC_API_KEY=키 를 적었는지, 키가 삭제되거나 만료되지 않았는지 확인하세요. 이미 받은 답은 저장되어 있습니다.")
            if not done:
                return 2

    # ------------------------------------------------------------ 결과 정리
    judgments, total = [], {"input": 0, "output": 0, "cache_read": 0, "cache_write": 0}
    for it in items:
        d = done.get(it["code"])
        if d is None:
            continue
        cites = [r for r in data["results"] if r["code"] == it["code"]]
        pens = [r for r in data["penalty_results"] if r["code"] == it["code"]]
        _, ids, reg = build_item(it, cites, pens, data)
        full_reg = dict(common_reg, **reg)
        lines, bad = resolve_lines(d.get("answer"), full_reg)
        evidence, bad_ev = resolve_evidence(d.get("answer"), full_reg)
        bad += bad_ev
        cells = {p["셀"] for p in it.get("처벌수준") or []}
        bad += [f"처벌 수준: 체크리스트에 없는 칸 {f['cell']}" for f in ((d.get("answer") or {}).get("penalty") or {}).get("fixes") or []
                if f["cell"] not in cells]
        row = {"code": it["code"], "ok": d["ok"], "source": d.get("source"), "model": d.get("model"),
               "error": d.get("error"), "problems": list(d.get("problems", [])) + bad, "answer": d.get("answer"),
               "cite_info": {}, "cite_lines": lines, "fix_evidence": evidence}
        for cid, r in ids.items():
            row["cite_info"][cid] = {"cell": r["cell"], "col": r["col"], "rule": r["rule"], "label": r["label"], "title": r["title"],
                                     "verdict": r["verdict"]}
        judgments.append(row)
        if d.get("source") == "호출" and d.get("usage"):
            for k in total:
                total[k] += d["usage"][k]

    out_json = src.parent / f"현행화_판단_{stamp}.json"
    # --only/--limit로 나눠 실행해도 같은 결과 JSON과 모델 설정에서 이미 받은 판단은 보존한다.
    # 결과 지문이 없는 옛 판단 파일은 다른 대조 결과에서 왔을 수 있어 자동 병합하지 않는다.
    merged = {}
    if out_json.is_file():
        try:
            previous = json.loads(out_json.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            previous = None
        if (isinstance(previous, dict)
                and previous.get("result_fingerprint") == result_fingerprint
                and str(previous.get("prompt_version")) == PROMPT_VERSION
                and previous.get("model") == model
                and previous.get("effort") == effort):
            merged.update({j["code"]: j for j in previous.get("judgments") or [] if isinstance(j, dict) and j.get("code")})
    merged.update({j["code"]: j for j in judgments})
    order = {it["code"]: n for n, it in enumerate(data["items"])}
    judgments = sorted(merged.values(), key=lambda j: order.get(j["code"], len(order)))
    out_json.write_text(json.dumps({"model": model, "effort": effort, "prompt_version": PROMPT_VERSION,
                                    "result_fingerprint": result_fingerprint, "judgments": judgments},
                                   ensure_ascii=False, indent=1), encoding="utf-8")
    import report

    xlsx = src.parent / f"현행화_리포트_{stamp}.xlsx"
    notes = [f"폐지된 「{old}」의 대체 근거는 설정 파일에 적어 둔 후속 규정 「{s['rule']}」에서 찾았습니다. "
             "이 후속 관계는 법제처가 알려 준 것이 아니므로 맞는지 한 번 확인하세요."
             for old, s in (data.get("successors") or {}).items()]
    report.add_judgments(xlsx, data["items"], judgments, model, notes)

    ok = [j for j in judgments if j["ok"]]
    counts = {v: sum(1 for j in ok if j["answer"]["verdict"] == v) for v in VERDICTS}
    print("판정: " + ", ".join(f"{k} {v}" for k, v in counts.items()) + f", 실패 {len(judgments) - len(ok)}")
    if any(total.values()):
        cost = cost_of(model, total)
        print(f"이번 호출 토큰: 입력 {total['input']:,} / 캐시 읽기 {total['cache_read']:,} / 캐시 쓰기 {total['cache_write']:,} / 출력 {total['output']:,}"
              + (f" → 약 ${cost:.2f}" if cost is not None else ""))
    print(f"판단 결과: {out_json}")
    print(f"리포트에 'AI 판단' 시트 추가: {xlsx}")
    return 1 if declined else 0  # 새로 받기를 거절했으면 1: 받아 둔 판단만 적었다는 뜻이다


if __name__ == "__main__":
    sys.exit(main())
