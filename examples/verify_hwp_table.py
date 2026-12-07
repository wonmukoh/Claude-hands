"""Make a table with Korean in every cell through the 한글 web control, as on a 기안 page.

    py examples/verify_hwp_table.py [--keep]

Starts ``examples/hwp_target/target.hta`` under the 32-bit ``mshta.exe`` — the
same HwpODTCtrl in a 32-bit IE host, as K-에듀파인's WXSClient has it, with no
real draft in it — and drives it only through claude-hands (``engine="mshtml"``,
``call_control``), the way the MCP tool does:

  1. a paragraph with InsertText, then a selected word that must survive: the
     selection is released, not replaced, and the table goes in at the caret
  2. a 3×6 인사자료 table with InsertTable (header + one row, one row empty);
     the caret is left in the last cell
  3. moving to the empty row's first cell with Run("TableLeftCell") and
     filling it
  4. reading the body back (GetTextFile) and a picture of page 1 (CreatePageImage)

Before and after every call the cursor and the foreground window are compared;
a call that moves either fails. Needs the 한글 web control installed
(``Hnc\\HwpODTCtrl``). Nothing is saved anywhere but the picture.
"""

from __future__ import annotations

import ctypes
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from claude_hands import api  # noqa: E402
from claude_hands import actions  # noqa: E402
from claude_hands.win32.defs import force_utf8_output  # noqa: E402

HTA = ROOT / "examples" / "hwp_target" / "target.hta"
TITLE = "claude-hands 한글 컨트롤 검증 대상"
MSHTA32 = r"C:\Windows\SysWOW64\mshta.exe"
HEADER = ["번호", "내신구분", "소속", "직위", "성명", "비고"]
ROW = ["1", "관외", "어란진초등학교", "영양교사", "홍길동", "희망 지역 해남"]
user32 = ctypes.WinDLL("user32")


def state():
    pt = (ctypes.c_long * 2)()
    user32.GetCursorPos(pt)
    return user32.GetForegroundWindow(), tuple(pt)


def main() -> int:
    force_utf8_output()
    keep = "--keep" in sys.argv
    results: list[tuple[bool, str]] = []

    def check(label, ok, detail=""):
        results.append((bool(ok), label))
        print(("통과" if ok else "실패"), label, detail)

    si = subprocess.STARTUPINFO()
    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    si.wShowWindow = 4  # SW_SHOWNOACTIVATE
    proc = subprocess.Popen([MSHTA32, str(HTA)], startupinfo=si)
    try:
        found = []
        for _ in range(60):
            found = api.windows(title_contains=TITLE)
            if found:
                break
            time.sleep(0.5)
        if not found:
            print("시험 창이 뜨지 않았습니다.")
            return 1
        time.sleep(2.0)  # the control finishes loading after the window appears
        win = api.attach(hwnd=found[0].hwnd, engine="mshtml")
        session = win.session
        win.snapshot()
        ctrl = [n for n in session.tree.walk() if n.role == "custom" and "control" in n.patterns]
        check("한글 컨트롤 찾기", ctrl, ctrl[0].ref if ctrl else "")
        if not ctrl:
            return 1
        ref = ctrl[0].ref

        def call(method, *args, label):
            before = state()
            try:
                result = actions.call_control(session, ref, method, list(args), timeout=30)
            except Exception as exc:  # noqa: BLE001 - reported as a failure
                check(label, False, f"{type(exc).__name__}: {exc}")
                return None
            after = state()
            moved = [w for w, b, a in (("전경", before[0], after[0]), ("커서", before[1], after[1])) if b != a]
            check(label, result.ok and not moved,
                  (result.detail or "") + (f" / 바뀜: {moved}" if moved else ""))
            return result

        call("InsertText", "인사자료 명단(시험)\n선택 시험 단어", label="문단 넣기(InsertText)")
        # Select the last word; the table must go after it, not replace it.
        call("Run", "MoveSelWordBegin", label="단어 선택")
        rows = "\n".join(["\t".join(HEADER), "\t".join(ROW)])
        call("InsertTable", 3, 6, rows, label="3×6 표 넣기(InsertTable)")
        for i in range(5):
            call("Run", "TableLeftCell", label=f"칸 이동(TableLeftCell) {i + 1}")
        call("InsertText", "2", label="빈 줄 첫 칸에 글(InsertText)")

        body = actions.call_control(session, ref, "GetTextFile", ["UNICODE", ""]).value or ""
        wanted = HEADER + ROW + ["인사자료 명단(시험)", "선택 시험", "단어"]
        missing = [t for t in wanted if t not in body]
        check("본문에 모든 칸과 앞 글이 남아 있음", not missing, f"{len(body)}자, 없음: {missing}")
        lines = [line.strip() for line in body.splitlines()]
        check("빈 줄 첫 칸에 「2」, 둘째 줄 첫 칸은 「1」 그대로", "2" in lines and "1" in lines and "12" not in lines)

        shot = Path(tempfile.gettempdir()) / "claude-hands-hwp-table.png"
        if shot.exists():
            shot.unlink()
        r = actions.call_control(session, ref, "CreatePageImage", [str(shot), 0, 96, 24, "png"])
        made = sorted(shot.parent.glob(shot.stem + ".*"))
        check("1쪽 그림", r.ok or made, ", ".join(str(p) for p in made))
    finally:
        if not keep:
            proc.kill()
    print(f"\n{sum(ok for ok, _ in results)}/{len(results)} 통과")
    return 0 if all(ok for ok, _ in results) else 1


if __name__ == "__main__":
    sys.exit(main())
