"""Wrap a 기안 body by 어절 and hang its numbered items, through the 한글 web control.

    py examples/verify_hwp_items.py [--keep] [--out FOLDER]

Same stand-in as ``verify_hwp_table.py``: ``examples/hwp_target/target.hta``
under the 32-bit ``mshta.exe``, no real draft. The body is laid out as K-에듀파인
has it — a 누름틀 「본문」 in a table cell, 굴림체 12pt, the document in form mode
(``EditMode`` 2) — and ``FormatItems`` is called the way the MCP tool calls it.

What counts as working is measured in the control, not taken from its answer:

  * before, at least one line ends in the middle of a word; after, none does
  * the text of the whole body is the same, letter for letter
  * a second call changes nothing, the caret comes back, paragraphs outside the
    누름틀 keep their shape
  * cursor and foreground window are where they were

Two pictures of page 1 (before, after) are left for a person to look at: that
the wrapped lines start under the item's first letter is seen there.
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

from claude_hands import actions, api  # noqa: E402
from claude_hands.mshtml.activex import WRITE, Method  # noqa: E402
from claude_hands.win32.defs import force_utf8_output  # noqa: E402

HTA = ROOT / "examples" / "hwp_target" / "target.hta"
TITLE = "claude-hands 한글 컨트롤 검증 대상"
MSHTA32 = r"C:\Windows\SysWOW64\mshta.exe"
BODY = [
    "1. 관련: 가나초등학교-0000(2026. 12. 1.)",
    "2. 위 호와 관련하여 외부 강사의 채용 전 확인 사항을 다음과 같이 안내하오니 각 담당자는 "
    "기한 안에 빠짐없이 확인하여 주시기 바랍니다.",
    "  가. 대상 강사는 학교에 출입하기 전에 성범죄경력 및 아동학대관련 범죄경력 조회 동의서를 "
    "제출하고 결과를 확인받은 뒤에 수업을 진행합니다.",
    "    1) 조회 결과는 담당자가 보관하고 개인정보보호법에 따라 처리하며 목적이 끝나면 지체 없이 "
    "파기하고 파기대장에 기록합니다.",
    "",
    "번호가 없는 문단도 줄은 어절 단위로 넘어가야 하므로 여기에 두 줄이 넘는 긴 문장을 하나 더 "
    "적어 두고 왼쪽 끝이 그대로인지 봅니다.",
    "붙임  1. 외부 강사 범죄경력 조회 동의서 양식과 작성 방법 안내 자료 및 제출처 목록을 하나로 묶은 "
    "파일 1부.  끝.",
]
ITEMS = 5
user32 = ctypes.WinDLL("user32")

# Test set-up only, never on the allowlist: this window holds no draft.
FONT = (
    "var x = c.CreateAction('CharShape'), s = x.CreateSet(); x.GetDefault(s); "
    "var f = ['Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User']; "
    "for (var i = 0; i < 7; i++) { s.SetItem('FaceName' + f[i], a[0]); s.SetItem('FontType' + f[i], 1); } "
    "s.SetItem('Height', 1200); return !!x.Execute(s);"
)
SHAPE = (
    "c.SetPos(a[0], a[1], a[2]); var x = c.CreateAction('ParagraphShape'), s = x.CreateSet(); x.GetDefault(s); "
    "return s.Item('BreakNonLatinWord') + ',' + s.Item('Indentation') + ',' + s.Item('LeftMargin');"
)
# One cell as wide as the text column (WidthType 0), as the 기안 form has it.
CELL = (
    "var x = c.CreateAction('TableCreate'), s = x.CreateSet(); x.GetDefault(s); "
    "s.SetItem('Rows', 1); s.SetItem('Cols', 1); s.SetItem('WidthType', 0); s.SetItem('HeightType', 0); "
    "return !!x.Execute(s);"
)
# Every line end of one paragraph in a single call: asking per line took a minute.
LINE_ENDS = (
    "var pos = a[2], out = []; for (var i = 0; i < 40; i++) { c.SetPos(a[0], a[1], pos); c.Run('MoveLineEnd'); "
    "var e = c.GetPosBySet().Item('Pos'); out.push(e); if (e >= a[3] || e < pos) { break; } pos = e + 1; } "
    "return out.join(',');"
)
AT = "var p = c.GetPosBySet(); return p.Item('List') + ',' + p.Item('Para') + ',' + p.Item('Pos');"


def state():
    pt = (ctypes.c_long * 2)()
    user32.GetCursorPos(pt)
    return user32.GetForegroundWindow(), tuple(pt)


def main() -> int:
    force_utf8_output()
    out = Path(sys.argv[sys.argv.index("--out") + 1]) if "--out" in sys.argv else Path(tempfile.gettempdir())
    results: list[bool] = []

    def check(label, ok, detail=""):
        results.append(bool(ok))
        print("통과" if ok else "실패", label, detail)

    si = subprocess.STARTUPINFO()
    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    si.wShowWindow = 4  # SW_SHOWNOACTIVATE
    proc = subprocess.Popen([MSHTA32, str(HTA)], startupinfo=si)
    try:
        found = []
        for _ in range(60):
            found = [w for w in api.windows(title_contains=TITLE) if w.pid == proc.pid]
            if found:
                break
            time.sleep(0.5)
        if not found:
            print("시험 창이 뜨지 않았습니다.")
            return 1
        time.sleep(2.0)
        win = api.attach(hwnd=found[0].hwnd, engine="mshtml")
        session = win.session
        win.snapshot()
        ref = next(n.ref for n in session.tree.walk() if n.role == "custom" and "control" in n.patterns)
        _node, element, pattern = actions._control_target(session, ref, "Run")

        def js(body, *args):
            spec = Method(WRITE, tuple("abcdef"), body=body)
            return actions._call(element, lambda: pattern.Call("Setup", spec, list(args), 30.0), _timeout=45)

        def call(method, *args):
            return actions.call_control(session, ref, method, list(args), timeout=60)

        def text():
            return call("GetTextFile", "UNICODE", "").value

        def where():
            return tuple(int(v) for v in js(AT).split(","))

        def cut_words():
            """Line ends that fall inside a word, as (paragraph, before, after)."""
            cuts = []
            for i, line in enumerate(BODY):
                shift = first[2] if i == 0 else 0
                ends = js(LINE_ENDS, first[0], first[1] + i, shift, shift + len(line))
                for end in (int(e) - shift for e in str(ends).split(",")):
                    if 0 < end < len(line) and line[end - 1] != " " and line[end] != " ":
                        cuts.append((i + 1, line[max(0, end - 4):end], line[end:end + 4]))
            return cuts

        def picture(name):
            path = out / f"claude-hands-hwp-items-{name}.bmp"
            r = actions.call_control(session, ref, "CreatePageImage", [str(path), 0, 96, 24, "bmp"], overwrite=True)
            return r.ok, str(path)

        call("InsertText", "누름틀 밖 문단입니다. 이 문단의 모양은 바뀌면 안 되므로 앞뒤로 되읽어 견줍니다.\n")
        js(CELL)
        call("CreateField", "본문", "", "본문")
        call("PutFieldText", "본문", "\n".join(BODY))
        js("c.MoveToField('본문', true, true, true); return 1;")
        js(FONT, "굴림체")
        call("Run", "Cancel")
        js("c.EditMode = 2; return 1;")
        js("c.MoveToField(a[0], true, true, false); return 1;", "본문")
        first = where()

        before, cuts = text(), cut_words()
        outside = js(SHAPE, 0, 0, 0)
        check("바꾸기 전에는 낱말이 줄 끝에서 잘림", cuts, cuts)
        picture("before")

        js("c.SetPos(a[0], a[1], a[2]); return 1;", first[0], first[1] + 2, 7)
        caret, seen = where(), state()
        r = call("FormatItems", "본문")
        now = state()  # at once: a person moving the mouse later is not this call
        check("FormatItems(본문)", r.ok and f"번호 항목 {ITEMS}개" in r.detail, r.detail)
        moved = [w for w, b, n in zip(("전경", "커서"), seen, now) if b != n]
        check("커서·전경 창 그대로", not moved, f"바뀜: {moved}" if moved else "")
        check("캐럿이 제자리로 돌아옴", where() == caret, where())
        check("본문 글자 그대로", text() == before, f"{len(before):,}자")
        left = cut_words()
        check("줄 끝에서 잘린 낱말 없음", not left, left)
        shapes = [js(SHAPE, first[0], first[1] + i, first[2] if i == 0 else 0) for i in range(len(BODY))]
        check("번호 없는 문단은 내어쓰기 없음", shapes[4] == shapes[5] == "0,0,0", shapes)
        check("누름틀 밖 문단 모양 그대로", js(SHAPE, 0, 0, 0) == outside, outside)
        ok, path = picture("after")
        check("1쪽 그림", ok, path)

        r = call("FormatItems", "본문")
        again = [js(SHAPE, first[0], first[1] + i, first[2] if i == 0 else 0) for i in range(len(BODY))]
        check("두 번 불러도 같음", r.ok and again == shapes, again)

        js("c.SetPos(0, 0, 3); return 1;")
        r = call("FormatItems")
        check("누름틀을 비우면 커서 문단만", r.ok and "문단 1개" in r.detail, r.detail)

        r = call("FormatItems", "없는이름")
        check("없는 누름틀은 거절", not r.ok, r.detail)
        js("c.EditMode = 0; return 1;")
        r = call("FormatItems", "본문")
        check("읽기 전용 문서는 거절", not r.ok, r.detail)
    finally:
        if "--keep" not in sys.argv:
            proc.kill()
    print(f"\n{sum(results)}/{len(results)} 통과")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
