"""Which methods of a page's ActiveX controls may be called, and how.

K-에듀파인's 기안 page embeds two controls that do the real work: the 한글 web
control holding the document body, and HSAttach holding the attachments. Their
methods reach much further than any form field — a 한글 control can run
arbitrary editor actions and macros, HSAttach can post files to the server —
so nothing is callable unless it is listed here, per control, by class id.

Each method is filed under what it does to the user's world:

* ``read``  — answers a question; allowed even on a read-only server.
* ``write`` — changes the draft on screen, which the user still has to send.
* ``save``  — writes a file on this PC. The user asked for this explicitly:
  "발송은 내가 하더라도 임시저장은 하게 해줘".

What is left out is left out on purpose: opening another file over the draft
(``Open``), printing, macros and scripts, security modules and passwords, and
anything that posts to a server (``DoPost``). A method missing here should be
added deliberately, with the reason, not reached through a generic escape.

Kept free of COM so the allowlist and argument checks are testable anywhere.
"""

from __future__ import annotations

import json
import math
import os
import re
from dataclasses import dataclass, field
from typing import Any, Callable, Optional

from ..win32.defs import ClaudeHandsError

READ, WRITE, SAVE = "read", "write", "save"
KIND_LABELS = {READ: "읽기", WRITE: "쓰기", SAVE: "파일 저장"}


@dataclass(frozen=True)
class Method:
    kind: str
    params: tuple[str, ...] = ()
    property: bool = False
    """Read as ``control.Name`` rather than called as ``control.Name()``."""
    path_in: Optional[int] = None
    """Index of an argument naming a local file the control will read."""
    path_out: Optional[int] = None
    """Index of an argument naming a local file the control will write."""
    check: Optional[Callable[[list], None]] = None
    body: Optional[str] = None
    """Page-side JScript run instead of ``control.Name(...)``, for a step the
    control only offers as several calls (an HAction: CreateAction, CreateSet,
    GetDefault, SetItem, Execute). ``c`` is the control, ``a`` the arguments."""
    expect: Optional[Callable[[list], list[str]]] = None
    """Texts the document must hold afterwards, checked by reading it back."""
    confirm: Optional[Callable[[Any], tuple[bool, str]]] = None
    """For a step that changes how the document looks but not what it says:
    reads the body's own report (its return value) and says whether it worked.
    The caller checks separately that the text is the same before and after."""

    def signature(self, name: str) -> str:
        return name if self.property else f"{name}({', '.join(self.params)})"


@dataclass(frozen=True)
class Control:
    label: str
    methods: dict[str, Method] = field(default_factory=dict)

    def describe(self) -> str:
        lines = []
        for kind in (READ, WRITE, SAVE):
            names = [m.signature(n) for n, m in self.methods.items() if m.kind == kind]
            if names:
                lines.append(f"  {KIND_LABELS[kind]}: " + ", ".join(names))
        return "\n".join(lines)


# --------------------------------------------------------------------------
# 한글 web control (HwpODTCtrl)
# --------------------------------------------------------------------------

# Editor actions that only move the caret, select, or edit text in place. Any
# other action id can open a dialog, print, or save somewhere unasked.
HWP_RUN_ACTIONS = {
    "Select", "SelectAll", "Cancel", "BreakPara", "BreakLine", "Delete",
    "DeleteBack", "DeleteWord", "DeleteLine", "Undo", "Redo",
    # Moving between the cells of a table: caret only, like the Move… actions
    # (measured 2026-12-08 in the HwpODTCtrl, no dialog).
    "TableRightCell", "TableLeftCell", "TableUpperCell", "TableLowerCell",
    "TableColBegin", "TableColEnd",
}


def _check_run(args: list) -> None:
    action = str(args[0]) if args else ""
    if action.startswith("Move") or action in HWP_RUN_ACTIONS:
        return
    if action == "TableCreate":
        raise ClaudeHandsError(
            "Run('TableCreate') 는 표 만들기 대화상자를 띄워 허용하지 않습니다. 표는 "
            "InsertTable(rows, cols, cells) 로 만드세요. cells 는 줄을 \\n, 칸을 \\t 로 나눈 글이고 "
            "표는 커서 자리에 들어갑니다."
        )
    if action.startswith(("ParagraphShape", "ParaShape")):
        raise ClaudeHandsError(
            f"Run({action!r}) 은 허용하지 않습니다. 줄을 어절 단위로 넘기고 번호 항목의 둘째 줄을 "
            "들여 쓰려면 FormatItems(field) 를 쓰세요. 누름틀 이름을 주면 그 안의 모든 문단, "
            "비우면 커서가 있는 문단만 바꿉니다."
        )
    raise ClaudeHandsError(
        f"Run({action!r}) 은 허용하지 않습니다. 커서 이동(Move…)과 "
        + ", ".join(sorted(HWP_RUN_ACTIONS))
        + " 만 됩니다. 다른 동작은 대화상자를 띄우거나 인쇄·저장을 할 수 있습니다."
    )


def _check_put_field_text(args: list) -> None:
    # 실측(2026-11-05, 기안 창 본문 누름틀): 한글 컨트롤의 PutFieldText 는 맨 \n 을
    # 지우고 \r\n 에서만 문단을 나눕니다. MCP/JSON 으로 오는 글은 \n 이라 여러 줄
    # 본문이 한 문단으로 붙고, 되읽기도 실패했습니다. 페이지에 넘기기 전에 바꿉니다.
    if len(args) > 1 and isinstance(args[1], str):
        args[1] = re.sub(r"\r?\n", "\r\n", args[1])


HWP_SETTEXTFILE_FORMATS = {"HWP", "HWPML2X"}


def _check_set_text_file(args: list) -> None:
    # 실측: 'TEXT'·'HTML' 은 문자 코드(인터넷 문서 종류) 모달 창을 띄워 기안 창을
    # 멈추게 하고 그 창은 「확인」이 안 먹습니다. 빈 형식은 WXSClient 를 죽입니다.
    fmt = str(args[1]).strip().upper() if len(args) > 1 and args[1] is not None else ""
    if fmt not in HWP_SETTEXTFILE_FORMATS:
        shown = args[1] if len(args) > 1 else ""
        raise ClaudeHandsError(
            f"SetTextFile 의 형식 {shown!r} 은(는) 허용하지 않습니다. "
            "'TEXT'·'HTML' 은 문자 코드 모달 창을 띄워 기안 창을 멈추게 하고, "
            "빈 형식은 WXSClient 를 비정상 종료시킵니다. 누름틀에 여러 줄 글을 넣으려면 "
            "PutFieldText(누름틀, 글) 를 쓰세요(\\n 줄바꿈을 자동으로 문단으로 바꿉니다). "
            "서식 있는 문서를 넣을 때만 'HWP' 또는 'HWPML2X' 를 쓰세요."
        )


# --- Tables and plain text at the caret (2026-12-08) ------------------------
#
# K-에듀파인 기안 bodies need tables (인사자료 명단 등), and none of the plain
# methods could make one: Run("TableCreate") opens the 표 만들기 dialog, whose
# fields take no value from outside; Insert/InsertDocument killed WXSClient;
# SetTextFile replaces the whole body. The control's own HAction route does it
# without any dialog — CreateAction("TableCreate") with Rows/Cols in its
# parameter set, then CreateAction("InsertText") per cell, moving with
# TableRightCell / TableLowerCell. Measured in the HwpODTCtrl (32-bit,
# 2026-12-08): a 3×6 table with Korean in every cell, read back by GetTextFile.
#
# Why these two are safe to allow when the generic CreateAction is not: they
# are fixed actions with fixed parameter names, and both only add at the caret,
# the way typing does. A selection is released first (Run("Cancel")), so
# nothing the user selected is replaced. No file, network, print or macro is
# reached, and Undo takes them back.

HWP_TABLE_MAX_ROWS = 200
HWP_TABLE_MAX_COLS = 30
HWP_TEXT_MAX = 100_000

_HWP_ACT = (
    "function act(id, items) { var x = c.CreateAction(id), s = x.CreateSet(); x.GetDefault(s); "
    "for (var k in items) { s.SetItem(k, items[k]); } return x.Execute(s); } "
    "function put(t) { var ls = String(t).split('\\n'), ok = true; "
    "for (var i = 0; i < ls.length; i++) { if (i) { c.Run('BreakPara'); } "
    "if (ls[i]) { ok = !!act('InsertText', { Text: ls[i] }) && ok; } } return ok; } "
    "c.Run('Cancel'); "
)


def _text_arg(value: Any, what: str) -> str:
    if not isinstance(value, str):
        raise ClaudeHandsError(f"{what} 은(는) 문자열이어야 합니다.")
    if len(value) > HWP_TEXT_MAX:
        raise ClaudeHandsError(f"{what} 가 너무 깁니다({len(value):,}자). {HWP_TEXT_MAX:,}자까지 됩니다.")
    return value.replace("\r\n", "\n").replace("\r", "\n")


def _check_insert_text(args: list) -> None:
    if not args:
        raise ClaudeHandsError("InsertText(text) 에는 넣을 글이 필요합니다.")
    args[0] = _text_arg(args[0], "text")
    if not args[0].strip():
        raise ClaudeHandsError("InsertText 에 넣을 글이 비어 있습니다.")


def _table_grid(cells: str) -> list[list[str]]:
    rows = cells.split("\n")
    while rows and rows[-1] == "":
        rows.pop()
    return [row.split("\t") for row in rows]


def _check_insert_table(args: list) -> None:
    while len(args) < 3:
        args.append(None)
    rows, cols, cells = args[0], args[1], args[2]
    grid: list[list[str]] = []
    if cells is not None:
        grid = _table_grid(_text_arg(cells, "cells"))
    for value, what in ((rows, "rows"), (cols, "cols")):
        if value is not None and (isinstance(value, bool) or not isinstance(value, (int, float))
                                  or int(value) != value):
            raise ClaudeHandsError(f"{what} 는 정수여야 합니다: {value!r}")
    rows = int(rows) if rows is not None else len(grid)
    cols = int(cols) if cols is not None else max((len(r) for r in grid), default=0)
    if not 1 <= rows <= HWP_TABLE_MAX_ROWS or not 1 <= cols <= HWP_TABLE_MAX_COLS:
        raise ClaudeHandsError(
            f"표 크기 {rows}×{cols} 는 만들 수 없습니다. 줄 1~{HWP_TABLE_MAX_ROWS}, "
            f"칸 1~{HWP_TABLE_MAX_COLS} 입니다. rows·cols 를 주거나 cells 에 글을 주세요."
        )
    if len(grid) > rows or any(len(r) > cols for r in grid):
        raise ClaudeHandsError(
            f"cells 가 표({rows}×{cols})보다 큽니다: {len(grid)}줄, 가장 긴 줄 "
            f"{max((len(r) for r in grid), default=0)}칸. rows·cols 를 늘리거나 비워 두세요."
        )
    for row in grid:
        for cell in row:
            if "\n" in cell:  # pragma: no cover - split on \n above
                raise ClaudeHandsError("칸 하나 안의 줄바꿈은 cells 로 넣을 수 없습니다.")
    args[:] = [rows, cols, "\n".join("\t".join(r) for r in grid)]


def _expect_text(args: list) -> list[str]:
    return [line for line in str(args[0]).split("\n") if line.strip()]


def _expect_table(args: list) -> list[str]:
    return [cell for row in _table_grid(str(args[2])) for cell in row if cell.strip()]


HWP_INSERT_TEXT = _HWP_ACT + "return put(a[0]);"

HWP_INSERT_TABLE = _HWP_ACT + (
    "var R = a[0], C = a[1], rows = a[2] ? String(a[2]).split('\\n') : []; "
    "if (!act('TableCreate', { Rows: R, Cols: C, WidthType: 2, HeightType: 0 })) { return false; } "
    "var ok = true; "
    "for (var r = 0; r < R; r++) { var cs = r < rows.length ? rows[r].split('\\t') : []; "
    "for (var k = 0; k < C; k++) { if (k < cs.length && cs[k]) { ok = put(cs[k]) && ok; } "
    "if (k < C - 1) { c.Run('TableRightCell'); } } "
    "if (r < R - 1) { c.Run('TableLowerCell'); c.Run('TableColBegin'); } } "
    "return ok;"
)


# --- Paragraph shape of numbered items (2026-12-22) -------------------------
#
# 공문 wraps by 어절 and lines the wrapped lines of 「1. …」「  가. …」 up with
# the first letter of the item. Measured in the HwpODTCtrl:
#
# * CreateAction("ParagraphShape"), set ParaShape, takes BreakNonLatinWord —
#   0 keeps 어절 whole, 1 (the control's default) splits them. It reads the
#   other way round, so it is written down here once.
# * Run("ParagraphShapeIndentAtCaret") hangs the paragraph at the caret and
#   opens nothing. It measures the laid-out line, so it is right for any font
#   and for the spaces 양쪽 맞춤 stretches; a width counted from the letters is
#   not. The break unit has to be set first: it changes that stretching.
# * Character positions are not text offsets — a 누름틀 start takes 8 — so the
#   caret position is confirmed by reading back the text selected up to it.
# * With EditMode 0 (읽기 전용) the first call still lands and the second does
#   not, so that document is refused before anything is touched.
#
# Only these two properties of existing paragraphs change. Nothing is typed or
# deleted, and the selection made for reading is released again.

HWP_ITEM_MAX_PARAGRAPHS = 300

_WS = r"[ \t\u00a0\u3000]"
_GANADA = "\\uac00\\ub098\\ub2e4\\ub77c\\ub9c8\\ubc14\\uc0ac\\uc544\\uc790\\ucc28\\uce74\\ud0c0\\ud30c\\ud558"

# 「1.」「가.」「1)」「가)」「(1)」「(가)」「①」, optionally after 「붙임」. A date such
# as 「12. 1.(화)」 is not an item. One source for JScript and for the tests.
HWP_ITEM_PREFIX = (
    "^" + _WS + "*(?:\\ubd99" + _WS + "*\\uc784" + _WS + "+)?"
    r"(?:\d{1,2}\.(?!" + _WS + r"*\d{1,2}\.)|[" + _GANADA + r"]\."
    r"|\d{1,2}\)|[" + _GANADA + r"]\)|\(\d{1,2}\)|\([" + _GANADA + r"]\)|[\u2460-\u2473])"
    + _WS + "+(?=[^ \\t\\u00a0\\u3000\\r\\n])"
)

HWP_FORMAT_ITEMS = (
    "var item = /" + HWP_ITEM_PREFIX + "/, max = " + str(HWP_ITEM_MAX_PARAGRAPHS) + "; "
    "function at() { var p = c.GetPosBySet(); return [p.Item('List'), p.Item('Para'), p.Item('Pos')]; } "
    "function picked() { var t = String(c.GetTextFile('UNICODE', 'saveblock') || ''); c.Run('Cancel'); "
    "return t.replace(/^\\ufeff/, ''); } "
    "function shape(set) { var x = c.CreateAction('ParagraphShape'), s = x.CreateSet(); x.GetDefault(s); "
    "if (set) { s.SetItem('BreakNonLatinWord', 0); x.Execute(s); return null; } "
    "return [s.Item('BreakNonLatinWord'), s.Item('Indentation')]; } "
    "if (c.EditMode === 0) { return 'readonly'; } "
    "c.Run('Cancel'); var home = at(), from = home, to = home, base = 0; "
    "if (a[0] !== null) { if (!c.FieldExist(a[0])) { return 'nofield'; } "
    "c.MoveToField(a[0], true, true, false); from = at(); base = from[2]; "
    "c.MoveToField(a[0], true, false, false); to = at(); } "
    "var list = from[0], n = 0, items = 0, bad = []; "
    "try { if (to[0] !== list || to[1] < from[1]) { return 'range'; } "
    "if (to[1] - from[1] >= max) { return 'toomany'; } "
    "c.SetPos(list, from[1], base); "
    "for (var p = from[1]; p <= to[1]; p++) { var b = p === from[1] ? base : 0, ok = true; "
    "c.SetPos(list, p, b); shape(true); "
    "c.Run('MoveSelParaEnd'); var m = item.exec(picked()); "
    "if (m) { items++; var want = m[0], o = b + want.length, end = o + 64, hit = false; "
    "for (; o <= end && !hit; o++) { c.SetPos(list, p, b); c.SelectText(p, b, p, o); "
    "if (picked() === want) { hit = true; c.SetPos(list, p, o); c.Run('ParagraphShapeIndentAtCaret'); } } "
    "ok = hit; } "
    "c.SetPos(list, p, b); var now = shape(false); "
    "if (at()[1] !== p || now[0] !== 0 || (m && !(now[1] < 0))) { ok = false; } "
    "n++; if (!ok) { bad.push(p - from[1] + 1); } } "
    "return 'done|' + n + '|' + items + '|' + bad.join(','); } "
    "finally { c.Run('Cancel'); c.SetPos(home[0], home[1], home[2]); }"
)

_FORMAT_ITEMS_REFUSED = {
    "readonly": "문서가 읽기 전용이라 문단 모양을 바꾸지 않았습니다.",
    "nofield": "그 이름의 누름틀이 없습니다. GetFieldList 로 이름을 확인하세요.",
    "range": "누름틀의 시작과 끝이 같은 글 영역에 있지 않아 바꾸지 않았습니다.",
    "toomany": f"문단이 {HWP_ITEM_MAX_PARAGRAPHS}개를 넘어 바꾸지 않았습니다.",
}


def _check_format_items(args: list) -> None:
    while len(args) < 1:
        args.append(None)
    if args[0] is None:
        return
    if not isinstance(args[0], str) or not args[0].strip() or "\x02" in args[0]:
        raise ClaudeHandsError(
            "FormatItems(field) 의 field 는 누름틀 이름 하나입니다. 커서가 있는 문단만 바꾸려면 비우세요."
        )


def _confirm_format_items(value: Any) -> tuple[bool, str]:
    parts = str(value).split("|")
    if parts[0] != "done" or len(parts) != 4:
        return False, _FORMAT_ITEMS_REFUSED.get(parts[0], f"컨트롤의 답을 알 수 없습니다: {value!r}")
    _, paragraphs, items, bad = parts
    if bad:
        return False, (
            f"문단 {paragraphs}개 가운데 {bad}번째가 되읽었을 때 바뀌어 있지 않습니다. "
            "그 문단은 직접 맞추세요."
        )
    return True, f"문단 {paragraphs}개를 어절 단위 줄 나눔으로, 그중 번호 항목 {items}개를 내어쓰기로 맞췄습니다."


HWP_CONTROL = Control(
    label="한글 컨트롤",
    methods={
        # read
        "GetTextFile": Method(READ, ("format", "option")),
        "GetPageText": Method(READ, ("pgno", "option")),
        "GetFieldList": Method(READ, ("number", "option")),
        "GetFieldText": Method(READ, ("fieldlist",)),
        "FieldExist": Method(READ, ("field",)),
        "GetCurFieldName": Method(READ, ("option",)),
        "GetHeadingString": Method(READ),
        "GetMetaTag": Method(READ, ("name",)),
        "GetMetaTagAll": Method(READ),
        "GetFontList": Method(READ, ("langid",)),
        "GetTableCellAddr": Method(READ, ("type",)),
        "GetViewStatus": Method(READ, ("nType",)),
        "IsSpellCheckCompleted": Method(READ),
        "PageCount": Method(READ, property=True),
        "IsModified": Method(READ, property=True),
        "IsEmpty": Method(READ, property=True),
        "Path": Method(READ, property=True),
        "Version": Method(READ, property=True),
        "EditMode": Method(READ, property=True),
        "ReadOnlyMode": Method(READ, property=True),
        "CurFieldState": Method(READ, property=True),
        # write
        "PutFieldText": Method(WRITE, ("fieldlist", "textlist"), check=_check_put_field_text),
        "MoveToField": Method(WRITE, ("field", "text", "start", "select")),
        "MoveToFieldEx": Method(WRITE, ("field", "text", "start", "select")),
        "MovePos": Method(WRITE, ("moveID", "para", "pos")),
        "SetPos": Method(WRITE, ("list", "para", "pos")),
        "SelectText": Method(WRITE, ("spara", "spos", "epara", "epos")),
        "SetTextFile": Method(WRITE, ("data", "format", "option"), check=_check_set_text_file),
        "InsertPicture": Method(
            WRITE,
            ("Path", "embedded", "sizeOption", "reverse", "watermark", "effect", "width", "height"),
            path_in=0,
        ),
        "CreateField": Method(WRITE, ("direction", "memo", "name")),
        "RenameField": Method(WRITE, ("oldname", "newname")),
        "SetCurFieldName": Method(WRITE, ("fieldname", "option", "direction", "memo")),
        "SetFieldViewOption": Method(WRITE, ("option",)),
        "Run": Method(WRITE, ("actid",), check=_check_run),
        "InsertText": Method(
            WRITE, ("text",), check=_check_insert_text, body=HWP_INSERT_TEXT, expect=_expect_text,
        ),
        "InsertTable": Method(
            WRITE, ("rows", "cols", "cells"), check=_check_insert_table, body=HWP_INSERT_TABLE,
            expect=_expect_table,
        ),
        "FormatItems": Method(
            WRITE, ("field",), check=_check_format_items, body=HWP_FORMAT_ITEMS,
            confirm=_confirm_format_items,
        ),
        # save
        "Save": Method(SAVE, ("save_if_dirty",)),
        "SaveAs": Method(SAVE, ("Path", "format", "arg"), path_out=0),
        "SaveDocument": Method(SAVE, ("szFileName", "szFileType"), path_out=0),
        "CreatePageImage": Method(SAVE, ("Path", "pgno", "resolution", "depth", "format"), path_out=0),
        "CreatePageImageEx": Method(
            SAVE, ("Path", "pgno", "resolution", "depth", "format", "options"), path_out=0
        ),
    },
)


# --------------------------------------------------------------------------
# HSAttach (핸디소프트 첨부 부품)
# --------------------------------------------------------------------------

# Adding to and taking from the list is editing the draft. Posting the list
# (DoPost) is the upload the user's own 결재올림 does, and Attach() opens a
# file picker that would block the page until a person closed it.
HSATTACH_CONTROL = Control(
    label="첨부 부품",
    methods={
        "getFilesCount": Method(READ),
        "getFileName": Method(READ, ("idx",)),
        "getFilePath": Method(READ, ("idx",)),
        "getFileSize": Method(READ, ("idx",)),
        "getTotalSize": Method(READ),
        "AttachCount": Method(READ, property=True),
        "MaxAttachSize": Method(READ, property=True),
        "MaxAttachCount": Method(READ, property=True),
        "DisableFileExt": Method(READ, property=True),
        "AddFile": Method(WRITE, ("sUrl",), path_in=0),
        "RemoveAt": Method(WRITE, ("idx",)),
    },
)


# Methods taken out after they did harm, kept here so the refusal says why
# and what to use instead rather than "not allowed" alone.
WITHDRAWN: dict[str, str] = {
    "Insert": (
        "Insert 는 뺐습니다. 2026. 12. 8. K-에듀파인 기안 창에서 부르자 WXSClient 가 죽었습니다"
        "(RPC unavailable). 표는 InsertTable(rows, cols, cells), 글은 InsertText(text) 로 커서 자리에 넣으세요."
    ),
    "InsertDocument": (
        "InsertDocument 는 뺐습니다. 2026. 12. 8. K-에듀파인 기안 창에서 부르자 WXSClient 가 죽었습니다"
        "(RPC unavailable). 표는 InsertTable(rows, cols, cells), 글은 InsertText(text) 로 커서 자리에 넣으세요."
    ),
}


CONTROLS: dict[str, Control] = {
    "bd9c32e4-3155-4691-8972-097d53b10052": HWP_CONTROL,
    "205d1f4f-db85-4393-ac6d-d3ff2434e37e": HSATTACH_CONTROL,
}


def normalise_clsid(classid: str) -> str:
    return classid.lower().replace("clsid:", "").strip().strip("{}")


def control_for(classid: str) -> Optional[Control]:
    return CONTROLS.get(normalise_clsid(classid))


# --------------------------------------------------------------------------
# Checking a call before it reaches the page
# --------------------------------------------------------------------------


def lookup(control: Control, method: str) -> Method:
    spec = control.methods.get(method)
    if spec is not None:
        return spec
    if control is HWP_CONTROL and method in WITHDRAWN:
        raise ClaudeHandsError(WITHDRAWN[method])
    # Method names are case-sensitive to the control. A near miss is far more
    # likely a typo than a request for something else.
    for name, candidate in control.methods.items():
        if name.lower() == method.lower():
            raise ClaudeHandsError(f"{method!r} 가 아니라 {name!r} 입니다 (대소문자 구분).")
    raise ClaudeHandsError(
        f"{control.label}의 {method!r} 는 부를 수 없습니다. 허용된 것:\n{control.describe()}\n"
        "목록에 없는 것은 일부러 뺀 것입니다(다른 파일 열기·인쇄·매크로·서버 전송). "
        "필요하면 claude-hands 담당에게 이유와 함께 요청하세요."
    )


def check_call(spec: Method, name: str, args: list, *, overwrite: bool = False) -> list:
    """Validate ``args`` for ``spec`` and return them with paths normalised."""

    args = list(args)
    if spec.property and args:
        raise ClaudeHandsError(f"{name} 은(는) 속성이라 인자를 받지 않습니다.")
    if len(args) > len(spec.params):
        raise ClaudeHandsError(
            f"인자가 너무 많습니다: {spec.signature(name)} 는 {len(spec.params)}개까지 받습니다."
        )
    for value in args:
        if value is not None and not isinstance(value, (str, int, float, bool)):
            raise ClaudeHandsError(
                f"인자는 문자열·숫자·참거짓·null 만 됩니다: {type(value).__name__}"
            )
        if isinstance(value, float) and not math.isfinite(value):
            raise ClaudeHandsError("인자에 무한대나 NaN 은 쓸 수 없습니다.")
    if spec.path_in is not None and spec.path_in < len(args):
        args[spec.path_in] = local_path(args[spec.path_in], must_exist=True)
    if spec.path_out is not None:
        if spec.path_out >= len(args):
            raise ClaudeHandsError(f"{spec.signature(name)} 에는 저장할 경로가 필요합니다.")
        args[spec.path_out] = local_path(args[spec.path_out], overwrite=overwrite)
    if spec.check is not None:
        spec.check(args)
    return args


_DRIVE_PATH = re.compile(r"^[A-Za-z]:[\\/]")


def local_path(value: Any, *, must_exist: bool = False, overwrite: bool = True) -> str:
    """A file on this PC, given as an absolute path.

    The 한글 control and HSAttach both accept URLs and network paths where a
    file name goes. Neither is what anyone means by "save it" or "attach this",
    and a network path would carry the document off the machine.
    """

    if not isinstance(value, str) or not value.strip():
        raise ClaudeHandsError("파일 경로는 비어 있지 않은 문자열이어야 합니다.")
    text = value.strip()
    if not _DRIVE_PATH.match(text):
        raise ClaudeHandsError(
            f"{text!r} 는 이 PC 의 절대 경로가 아닙니다. C:\\... 처럼 드라이브 문자로 시작하는 "
            "경로만 됩니다(네트워크 경로·URL 은 받지 않습니다)."
        )
    path = os.path.normpath(text)
    if must_exist and not os.path.isfile(path):
        raise ClaudeHandsError(f"파일이 없습니다: {path}")
    if not must_exist:
        folder = os.path.dirname(path)
        if not os.path.isdir(folder):
            raise ClaudeHandsError(f"저장할 폴더가 없습니다: {folder}")
        if os.path.exists(path) and not overwrite:
            raise ClaudeHandsError(
                f"이미 있는 파일입니다: {path}\n"
                "덮어쓰면 그 파일의 원래 내용은 사라집니다. 다른 이름을 쓰거나, 덮어써도 되는지 "
                "사용자에게 확인한 뒤 overwrite=True 로 부르세요."
            )
    return path


# --------------------------------------------------------------------------
# The call as the page runs it
# --------------------------------------------------------------------------


def js_literal(value: Any) -> str:
    """``value`` as a JScript literal that IE5 quirks mode parses.

    JSON with ``ensure_ascii`` is exactly that for these types: every non-ASCII
    character, quote and control character comes out as an escape, so nothing
    a caller passes can end the string early.
    """

    return json.dumps(value, ensure_ascii=True)


MISSING_CONTROL = "페이지가 바뀌어 컨트롤을 다시 찾지 못했습니다. snapshot 을 다시 찍으세요."


def call_script(element_ref: str, name: str, spec: Method, args: list, slot: str) -> str:
    """The page-side statement that makes the call and leaves its result in ``slot``."""

    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", name):  # pragma: no cover - allowlist names
        raise ClaudeHandsError(f"메서드 이름이 올바르지 않습니다: {name!r}")
    literals = ", ".join(js_literal(a) for a in args)
    if spec.body is not None:
        target = f"(function (c, a) {{ {spec.body} }})(c, [{literals}])"
    elif spec.property:
        target = f"c.{name}"
    else:
        target = f"c.{name}({literals})"
    return (
        "(function () { var c, r, t, s = ''; "
        f"try {{ c = {element_ref}; "
        f"if (!c) {{ throw new Error({js_literal(MISSING_CONTROL)}); }} "
        f"r = {target}; t = typeof r; "
        "try { s = (r === null || r === undefined) ? '' : String(r); } catch (e2) { t = 'unknown'; } "
        f"document.{slot} = t + '\\x1f' + s; "
        f"}} catch (e) {{ document.{slot} = 'error\\x1f' + (e.message || e.description || e); }} "
        "})();"
    )


class ControlCallError(ClaudeHandsError):
    """The control itself refused the call."""


def decode(raw: str) -> Any:
    kind, _, text = raw.partition("\x1f")
    if kind == "error":
        raise ControlCallError(f"컨트롤이 거절했습니다: {text}")
    if kind == "string":
        return text
    if kind == "boolean":
        return text == "true"
    if kind == "number":
        number = float(text)
        return int(number) if number.is_integer() else number
    if kind in {"undefined", "object"} and text in {"", "null"}:
        return None
    # A COM object or array came back. The call happened; its answer simply
    # cannot travel as text.
    return f"({kind} — 글자로 돌려줄 수 없는 값)"
