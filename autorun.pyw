"""오토런: 버튼 하나로 체크리스트 현행화를 끝까지 돌리는 창.

    체크리스트_현행화_오토런.cmd 를 두 번 누르면 이 창이 뜬다. 엑셀 파일을 그 아이콘 위에 끌어다 놓아도 된다.

'실행'을 누르면 update.py와 같은 순서로 돈다: 법제처 대조 → AI 판단 → 엑셀 반영.
- 'AI 판단 새로 받기'를 끄면(기본) Claude를 부르지 않는다. 전에 받아 둔 판단은 그대로 반영한다. 무료.
- 켜면 새로 받을 건수와 예상 비용을 먼저 보여 주고, '예'를 눌러야 호출한다.
"""
import datetime
import json
import os
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

HERE = Path(__file__).resolve().parent
OUT = HERE / "out"
MEMO = HERE / "autorun.json"  # 지난번에 쓴 엑셀 경로
PY = Path(sys.executable).with_name("python.exe")  # 창 없는 pythonw로 떠도 단계 실행은 python으로 한다
if not PY.is_file():
    PY = Path(sys.executable)
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
FONT = "맑은 고딕"


def remembered():
    try:
        p = json.loads(MEMO.read_text(encoding="utf-8")).get("xlsx", "")
    except (OSError, ValueError, AttributeError):
        return ""
    return p if p and Path(p).is_file() else ""


def locked(paths):
    """Excel에 열려 있어 새로 쓸 수 없는 파일 이름."""
    bad = []
    for p in paths:
        if p.is_file():
            try:
                with open(p, "r+b"):
                    pass
            except PermissionError:
                bad.append(p.name)
            except OSError:
                pass
    return bad


def newest(pattern):
    found = [p for p in OUT.glob("*.xlsx") if re.fullmatch(pattern, p.name)]
    return max(found, key=lambda p: p.stat().st_mtime) if found else None


def run_step(script, args, say, holder, quiet=False):
    """단계 하나를 따로 띄워 돌리고, 나오는 글을 한 줄씩 넘긴다. 반환: (종료 코드, 줄 목록)"""
    cmd = [str(PY), "-I", "-u", str(HERE / script)] + [str(a) for a in args]
    p = subprocess.Popen(cmd, cwd=str(HERE), stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                         stdin=subprocess.DEVNULL, creationflags=NO_WINDOW)
    holder["p"] = p
    lines = []
    for raw in p.stdout:
        line = raw.decode("utf-8", "replace").rstrip("\r\n")
        lines.append(line)
        if not quiet:
            say(line)
    p.wait()
    holder["p"] = None
    return p.returncode, lines


def pipeline(xlsx, want_ai, say, status, ask, holder):
    """대조 → AI 판단 → 엑셀 반영. 반환: (끝까지 갔는가, 한 줄 요약)"""
    stamp = datetime.date.today().strftime("%Y%m%d")
    outs = [OUT / f"현행화_{name}_{stamp}.xlsx" for name in ("리포트", "체크리스트_검토용", "체크리스트")]
    here = os.path.normcase(os.path.abspath(str(xlsx)))
    if any(os.path.normcase(os.path.abspath(str(p))) == here for p in outs):  # 그대로 돌리면 읽던 파일 위에 써서 그 파일이 망가진다
        return False, "고른 엑셀이 이 도구가 오늘 새로 쓰는 결과 파일입니다. 다른 이름으로 저장하거나 out 폴더 밖으로 옮긴 뒤 다시 고르세요."
    bad = locked(outs)
    if bad:
        return False, "결과 파일이 Excel에 열려 있습니다. 닫은 뒤 다시 실행하세요: " + ", ".join(bad)

    holder.pop("warn", None)
    status("1/3 법제처와 비교하는 중…")
    say("==== 1/3 법제처 대조 (무료) ====")
    rc, lines = run_step("run.py", [xlsx], say, holder)
    if rc:
        return False, "법제처 대조에서 멈췄습니다. 아래 기록을 확인하세요."
    fm = re.search(r"조회: 새로 호출 \d+건, 저장분 재사용 \d+건, 실패 (\d+)건", "\n".join(lines))
    failed = int(fm.group(1)) if fm else 0  # 법제처 조회 실패 건수: 0이 아니면 결과가 덜 된 것이다
    result = OUT / f"현행화_결과_{stamp}.json"
    if not result.is_file():  # 자정을 넘긴 경우 등: 가장 최근 결과를 쓴다
        found = list(OUT.glob("현행화_결과_*.json"))
        if not found:
            return False, "대조 결과 파일을 찾지 못했습니다."
        result = max(found, key=lambda p: p.stat().st_mtime)

    status("2/3 AI 판단…")
    say("")
    say("==== 2/3 AI 판단 ====")
    mode = "--cached-only"
    if want_ai:
        rc, lines = run_step("judge.py", [result, "--dry-run"], say, holder, quiet=True)
        text = "\n".join(lines)
        m = re.search(r"호출할 것 (\d+)개, 저장분 재사용 (\d+)개", text)
        c = re.search(r"예상 비용\(어림\): 약 (\$[\d.,]+ ~ \$[\d.,]+)", text)
        if rc or not m:
            say("새로 받을 건수를 세지 못해 AI를 부르지 않습니다.")
        elif int(m.group(1)) == 0:
            say("새로 받을 항목이 없습니다. 받아 둔 판단을 그대로 씁니다.")
        else:
            n, reuse, cost = int(m.group(1)), int(m.group(2)), c.group(1) if c else "계산하지 못함"
            say(f"새로 받을 항목 {n}개, 받아 둔 항목 {reuse}개, 예상 비용 약 {cost}")
            if ask(n, reuse, cost, failed):
                mode = "--yes"
                status(f"2/3 AI 판단을 받는 중… ({n}개 항목, 몇 분 걸립니다)")
            else:
                say("AI를 새로 부르지 않았습니다. 받아 둔 판단까지만 반영합니다.")
    else:
        say("AI를 새로 부르지 않습니다(무료). 받아 둔 판단이 있으면 그대로 반영합니다.")
    rc, _ = run_step("judge.py", [result, mode], say, holder)
    if rc:
        say("AI 판단 단계가 끝까지 가지 못했습니다. 받아 둔 판단까지만 반영합니다.")

    status("3/3 엑셀에 써 넣는 중…")
    say("")
    say("==== 3/3 엑셀 반영 (무료) ====")
    rc, lines = run_step("apply.py", [xlsx, result], say, holder)
    if rc:
        return False, "엑셀 반영에서 멈췄습니다. 아래 기록을 확인하세요."
    cells = next((re.match(r"(고친 칸 \d+개)", l).group(1) for l in lines if l.startswith("고친 칸")), "")
    state = next((l.replace("자동화 상태: ", "") for l in lines if l.startswith("자동화 상태:")), "")
    warn = next((l for l in lines if l.startswith("※ 법제처 조회 실패")), "")
    if warn or failed:  # 끝까지 갔어도 덜 된 결과임을 맨 앞에 알린다
        holder["warn"] = warn or f"※ 법제처 조회 실패 {failed}건. 이 결과는 현행화가 덜 된 것입니다."
        return True, "법제처 조회 실패가 있어 현행화가 덜 됐습니다. 잠시 뒤 다시 실행하세요." + (f" ({cells})" if cells else "")
    return True, "끝났습니다. " + " · ".join(x for x in (cells, state) if x)


class App:
    def __init__(self, root, first="", test=None):
        self.root, self.test = root, test or {}
        self.q, self.holder, self.running = queue.Queue(), {"p": None}, False
        root.title("체크리스트 현행화")
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        style = ttk.Style()
        style.configure("Big.TButton", font=(FONT, 13, "bold"), padding=(10, 12))
        f = ttk.Frame(root, padding=16)
        f.grid(sticky="nsew")
        f.columnconfigure(0, weight=1)
        f.rowconfigure(6, weight=1)

        ttk.Label(f, text="체크리스트 엑셀", font=(FONT, 10, "bold")).grid(row=0, column=0, sticky="w")
        self.path = tk.StringVar(value=os.path.normpath(first) if first else remembered())
        ttk.Entry(f, textvariable=self.path, width=78).grid(row=1, column=0, sticky="ew", pady=(4, 0))
        self.b_pick = ttk.Button(f, text="찾아보기…", command=self.browse)
        self.b_pick.grid(row=1, column=1, padx=(8, 0), pady=(4, 0))

        self.ai = tk.BooleanVar(value=False)
        self.c_ai = ttk.Checkbutton(f, variable=self.ai,
                                    text="AI 판단 새로 받기 (유료 · 부르기 전에 건수와 예상 비용을 보여 주고 묻습니다)")
        self.c_ai.grid(row=2, column=0, columnspan=2, sticky="w", pady=(12, 0))

        self.b_go = ttk.Button(f, text="실행", style="Big.TButton", command=self.start)
        self.b_go.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(12, 0))

        self.status = tk.StringVar(value="엑셀을 고르고 '실행'을 누르세요. 원본 엑셀은 고치지 않습니다.")
        ttk.Label(f, textvariable=self.status, font=(FONT, 10)).grid(row=4, column=0, columnspan=2, sticky="w", pady=(12, 0))
        self.bar = ttk.Progressbar(f, mode="determinate", value=0)
        self.bar.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(6, 0))

        box = ttk.Frame(f)
        box.grid(row=6, column=0, columnspan=2, sticky="nsew", pady=(10, 0))
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        self.log = tk.Text(box, height=16, width=96, wrap="word", state="disabled", font=(FONT, 9), relief="solid", borderwidth=1)
        self.log.tag_configure("head", font=(FONT, 9, "bold"))
        self.log.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(box, command=self.log.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.log.configure(yscrollcommand=sb.set)

        row = ttk.Frame(f)
        row.grid(row=7, column=0, columnspan=2, sticky="w", pady=(12, 0))
        self.b_review = ttk.Button(row, text="검토용 엑셀 열기", state="disabled",
                                   command=lambda: self.open(newest(r"현행화_체크리스트_검토용_\d{8}\.xlsx")))
        self.b_report = ttk.Button(row, text="리포트 열기", state="disabled",
                                   command=lambda: self.open(newest(r"현행화_리포트_\d{8}\.xlsx")))
        self.b_folder = ttk.Button(row, text="결과 폴더 열기", command=lambda: self.open(OUT))
        for n, b in enumerate((self.b_review, self.b_report, self.b_folder)):
            b.grid(row=0, column=n, padx=(0, 8))

        root.protocol("WM_DELETE_WINDOW", self.close)
        root.after(80, self.poll)
        if self.test.get("auto"):
            self.ai.set(bool(self.test.get("ai_decline")))
            root.after(400, self.start)
        elif self.test.get("shot"):
            root.after(900, self.finish_test)

    # ------------------------------------------------------------ 버튼
    def browse(self):
        start = Path(self.path.get()).parent if self.path.get() else HERE.parent
        p = filedialog.askopenfilename(parent=self.root, title="체크리스트 엑셀 고르기", initialdir=str(start),
                                       filetypes=[("엑셀 파일", "*.xlsx"), ("모든 파일", "*.*")])
        if p:
            self.path.set(os.path.normpath(p))

    def open(self, target):
        if target is None or not Path(target).exists():
            messagebox.showinfo("체크리스트 현행화", "아직 결과 파일이 없습니다. 먼저 '실행'을 누르세요.", parent=self.root)
            return
        os.startfile(str(target))

    def start(self):
        if self.running:
            return
        xlsx = self.path.get().strip().strip('"')
        if not xlsx or not Path(xlsx).is_file():
            messagebox.showwarning("체크리스트 현행화", "체크리스트 엑셀 파일을 먼저 골라 주세요.", parent=self.root)
            return
        if Path(xlsx).suffix.lower() != ".xlsx":
            messagebox.showwarning("체크리스트 현행화", "엑셀(.xlsx) 파일만 읽을 수 있습니다.", parent=self.root)
            return
        try:
            MEMO.write_text(json.dumps({"xlsx": os.path.normpath(xlsx)}, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass
        self.running = True
        self.set_busy(True)
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        want_ai = self.ai.get()

        def work():
            try:
                ok, summary = pipeline(xlsx, want_ai, lambda s: self.q.put(("log", s)), lambda s: self.q.put(("status", s)),
                                       self.ask, self.holder)
            except Exception as e:  # 창이 말없이 멈추지 않게 한다
                ok, summary = False, f"실행 중 오류가 났습니다: {type(e).__name__}: {e}"
            self.q.put(("done", (ok, summary)))

        threading.Thread(target=work, daemon=True).start()

    def ask(self, n, reuse, cost, failed=0):
        """작업 쪽에서 부른다. 물음 창은 화면 쪽에서 띄우고 답을 기다린다."""
        answer, ready = {}, threading.Event()
        self.q.put(("ask", (n, reuse, cost, failed, answer, ready)))
        ready.wait()
        return answer.get("yes", False)

    def set_busy(self, busy):
        for w in (self.b_go, self.b_pick, self.c_ai):
            w.configure(state="disabled" if busy else "normal")
        self.b_go.configure(text="실행 중…" if busy else "실행")
        if busy:
            self.bar.configure(mode="indeterminate")
            self.bar.start(12)
        else:  # 멈춘 자리에 조각이 남지 않게 빈 막대로 돌린다
            self.bar.stop()
            self.bar.configure(mode="determinate", value=0)

    def poll(self):
        try:
            while True:
                kind, v = self.q.get_nowait()
                if kind == "log":
                    self.log.configure(state="normal")
                    self.log.insert("end", v + "\n", "head" if v.startswith("====") else ())
                    self.log.see("end")
                    self.log.configure(state="disabled")
                elif kind == "status":
                    self.status.set(v)
                elif kind == "ask":
                    n, reuse, cost, failed, answer, ready = v
                    msg = (f"AI 판단을 새로 받을 항목: {n}개\n(받아 둔 {reuse}개는 다시 쓰므로 비용이 들지 않습니다)\n\n"
                           f"예상 비용: 약 {cost} (Claude API)\n\n"
                           + (f"※ 법제처 조회 실패 {failed}건: 대조 결과가 덜 된 상태입니다. 지금 받으면 덜 된 자료로 받게 되고, "
                              "조회가 다 된 뒤 그 항목을 다시(비용을 또 내고) 받아야 할 수 있습니다. "
                              "'아니요'를 누르고 잠시 뒤 다시 실행하는 것을 권합니다.\n\n" if failed else "")
                           + "계속할까요?\n'아니요'를 누르면 새로 받지 않고, 받아 둔 판단까지만 반영합니다.")
                    if self.test.get("auto"):  # 확인용 실행은 절대 '예'라고 답하지 않는다
                        self.q.put(("log", "[확인용] 물음 창 내용: " + msg.replace("\n", " / ")))
                        answer["yes"] = False
                    else:
                        answer["yes"] = messagebox.askyesno("비용이 드는 단계입니다", msg, icon="warning", default="no", parent=self.root)
                    ready.set()
                elif kind == "done":
                    ok, summary = v
                    self.running = False
                    self.set_busy(False)
                    self.status.set(summary)
                    if ok:
                        self.b_review.configure(state="normal")
                        self.b_report.configure(state="normal")
                    warn = self.holder.pop("warn", "")
                    if warn:  # 끝났다는 말만 보고 다 된 결과로 여기지 않게 따로 알린다
                        text = (warn.lstrip("※ ").split(". ")[0].rstrip(".") + ".\n\n"
                                "지금 나온 결과 파일은 법령 칸이 덜 고쳐진 것이니 쓰지 마세요.\n"
                                "잠시 뒤 '실행'을 다시 누르면 실패한 것만 다시 조회합니다.")
                        if self.test.get("auto"):
                            self.q.put(("log", "[확인용] 경고 창 내용: " + text.replace("\n", " / ")))
                        else:
                            messagebox.showwarning("법제처 조회 실패", text, parent=self.root)
                    if self.test.get("auto"):
                        self.root.after(700, self.finish_test)
        except queue.Empty:
            pass
        self.root.after(80, self.poll)

    def close(self):
        if self.running and not messagebox.askokcancel("체크리스트 현행화", "실행 중입니다. 닫으면 지금 단계에서 멈춥니다. 닫을까요?",
                                                       parent=self.root):
            return
        p = self.holder.get("p")
        if p is not None:
            try:
                p.terminate()
            except OSError:
                pass
        self.root.destroy()

    # ------------------------------------------------------------ 확인용 (--shot 그림파일, --auto)
    def finish_test(self):
        shot = self.test.get("shot")
        if shot:
            self.root.update()
            Path(shot).with_suffix(".txt").write_text(self.status.get() + "\n\n" + self.log.get("1.0", "end"), encoding="utf-8")
            try:
                from PIL import ImageGrab
                x, y = self.root.winfo_rootx(), self.root.winfo_rooty()
                ImageGrab.grab(bbox=(x, y, x + self.root.winfo_width(), y + self.root.winfo_height())).save(shot)
            except Exception as e:
                Path(shot).with_suffix(".err").write_text(repr(e), encoding="utf-8")
        self.root.destroy()


def main(argv):
    test, first, it = {}, "", iter(argv)
    for a in it:
        if a == "--shot":
            test["shot"] = next(it, "")
        elif a == "--auto":
            test["auto"] = True
        elif a == "--ai-decline":
            test["ai_decline"] = True
        elif not first:
            first = a
    try:  # 화면 배율이 100%가 아니어도 글자가 흐리지 않게 한다
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    if test:
        root.attributes("-topmost", True)
    App(root, first=first if first and Path(first).is_file() else "", test=test)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
