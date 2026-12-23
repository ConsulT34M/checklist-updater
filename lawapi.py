"""법제처 법령 MCP 서버(https://www.law.go.kr/lawmcp)를 코드에서 직접 호출한다.

LLM을 거치지 않고 정해진 도구를 정해진 인자로 부르므로, 같은 날 같은 입력이면 결과가 같다.
응답은 날짜별 폴더에 저장해 두어 다시 돌릴 때 서버를 또 부르지 않는다.
"""
import datetime
import hashlib
import json
import time
import urllib.request
from pathlib import Path

URL = "https://www.law.go.kr/lawmcp"


def unavailable(data):
    """서버가 오류 없이 "확인 불가"라고 답했으면 그 까닭을, 아니면 빈 글자를 돌려준다.

    법제처 쪽 일시 장애 때 이런 답이 온다. 내용이 없는 답이므로 조회 실패로 다룬다.
    """
    if not isinstance(data, dict) or data.get("결과") != "확인 불가":
        return ""
    why = next((v for k, v in data.items() if k.endswith("사유") and isinstance(v, str) and v), "")
    return why or str(data.get("안내") or "") or "까닭을 알려 주지 않음"


class LawApi:
    def __init__(self, cache_dir, url=URL, refresh=False, pause=0.2):
        self.url = url
        self.refresh = refresh
        self.pause = pause
        self.dir = Path(cache_dir) / datetime.date.today().strftime("%Y%m%d")
        self.dir.mkdir(parents=True, exist_ok=True)
        self.stats = {"호출": 0, "캐시": 0, "실패": 0}

    def call(self, tool, args, timeout=90):
        """{"ok", "data", "text", "error", "not_found"} 를 돌려준다.

        not_found 는 서버가 "찾지 못했다"고 답한 경우다(폐지된 규정, 없는 조문). 통신 장애와 구분한다.
        """
        key = hashlib.sha1(json.dumps([tool, args], sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()
        path = self.dir / f"{key}.json"
        if not self.refresh and path.exists():
            try:
                cached = json.loads(path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                # 중간에 프로세스가 끊겨 잘린 캐시는 버리고 서버에서 다시 받는다.
                cached = None
            # 옛 판이 저장해 둔 "확인 불가" 답은 쓰지 않고 다시 받는다.
            if isinstance(cached, dict) and not unavailable(cached.get("data")):
                self.stats["캐시"] += 1
                return cached

        body = json.dumps(
            {"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {"name": tool, "arguments": args}},
            ensure_ascii=False,
        ).encode("utf-8")
        req = urllib.request.Request(
            self.url,
            data=body,
            headers={
                "Content-Type": "application/json; charset=utf-8",
                "Accept": "application/json, text/event-stream",
                "User-Agent": "checklist-updater/0.1",
            },
        )
        out = None
        for attempt in range(3):
            try:
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    d = json.loads(resp.read().decode("utf-8"))
                err = d.get("error")
                result = d.get("result") or {}
                text = "\n".join(c.get("text", "") for c in result.get("content", []))
                try:
                    data = json.loads(text) if text else None
                except ValueError:
                    data = None
                message = (err or {}).get("message", "") if err else (text if result.get("isError") else "")
                out = {
                    "ok": not err and not result.get("isError"),
                    "data": data,
                    "text": text,
                    "error": message or None,
                    "not_found": "찾지 못했다" in message,
                }
                why = unavailable(data)
                if out["ok"] and why:  # 실패로 치고 저장하지 않는다. 곧바로 되묻지 않고 다음 실행 때 다시 받는다.
                    out.update(ok=False, error=f"법제처가 '확인 불가'로 답했습니다: {why}"[:300])
                break
            except Exception as e:  # 통신 장애: 잠깐 쉬고 다시 시도
                out = {"ok": False, "data": None, "text": "", "error": f"통신 오류: {e!r}", "not_found": False}
                time.sleep(2 + attempt * 3)
        self.stats["호출"] += 1
        if out["ok"] or out["not_found"]:
            path.write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
        else:
            self.stats["실패"] += 1
        time.sleep(self.pause)
        return out
