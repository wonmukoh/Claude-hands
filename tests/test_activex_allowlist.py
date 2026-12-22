"""What may be called on a page's ActiveX controls, and with what.

Nothing here touches COM: the allowlist and every check on the arguments run
before the page sees a call, so a refusal here is a refusal on Windows too.
"""

from __future__ import annotations

import re

import pytest

from claude_hands.mshtml.activex import (
    CONTROLS,
    HSATTACH_CONTROL,
    HWP_CONTROL,
    HWP_ITEM_PREFIX,
    READ,
    ControlCallError,
    call_script,
    check_call,
    control_for,
    decode,
    js_literal,
    local_path,
    lookup,
)
from claude_hands.win32.defs import ClaudeHandsError


def test_controls_are_known_by_class_id_however_the_page_spells_it():
    assert control_for("clsid:BD9C32E4-3155-4691-8972-097D53B10052") is HWP_CONTROL
    assert control_for("{205D1F4F-DB85-4393-AC6D-D3FF2434E37E}") is HSATTACH_CONTROL
    assert control_for("clsid:00000000-0000-0000-0000-000000000000") is None


# Each of these does something the user did not hand over: replaces the draft
# with another file, prints, runs a script, touches the security module, or
# posts the attachments to the server — which is what 결재올림 does.
NEVER = {
    "Open", "OpenDocument", "PrintDocument", "Clear", "RunScriptMacro", "GetScriptSource",
    "RegisterModule", "SetPrivateInfoPassword", "LockCommand", "ReplaceAction",
    "SetAutoSave", "VersionSave", "VersionDelete", "SetMetaTag", "RemoveMetaTag",
    "CreateAction", "AboutBox", "DoPost", "Attach", "RemoveAll",
}


def test_nothing_that_sends_prints_or_replaces_the_draft_is_callable():
    for control in CONTROLS.values():
        assert not NEVER & set(control.methods), control.label


@pytest.mark.parametrize("name", ["Open", "PrintDocument", "RunScriptMacro"])
def test_an_unlisted_method_is_refused_with_what_is_allowed(name):
    with pytest.raises(ClaudeHandsError) as caught:
        lookup(HWP_CONTROL, name)
    assert "GetTextFile" in str(caught.value) and "SaveAs" in str(caught.value)


def test_a_wrong_case_points_at_the_right_name():
    with pytest.raises(ClaudeHandsError, match="'GetTextFile'"):
        lookup(HWP_CONTROL, "gettextfile")


def test_the_user_asked_for_saving_so_it_is_there():
    for name in ("Save", "SaveAs", "CreatePageImage"):
        assert lookup(HWP_CONTROL, name).kind == "save"
    assert lookup(HWP_CONTROL, "GetTextFile").kind == READ


# --------------------------------------------------------------------------
# Arguments
# --------------------------------------------------------------------------


@pytest.mark.parametrize("action", ["MoveDocEnd", "MoveSelParaEnd", "SelectAll", "BreakPara", "Undo"])
def test_editor_actions_that_stay_in_the_text_may_run(action):
    check_call(lookup(HWP_CONTROL, "Run"), "Run", [action])


@pytest.mark.parametrize("action", ["FileSaveAs", "FilePrint", "Print", "FileOpen", "ScriptMacro"])
def test_editor_actions_that_open_dialogs_or_files_may_not(action):
    with pytest.raises(ClaudeHandsError, match="허용하지 않습니다"):
        check_call(lookup(HWP_CONTROL, "Run"), "Run", [action])


def test_a_property_takes_no_arguments():
    with pytest.raises(ClaudeHandsError, match="속성"):
        check_call(lookup(HWP_CONTROL, "PageCount"), "PageCount", [1])


def test_too_many_arguments_are_refused_before_the_page_sees_them():
    with pytest.raises(ClaudeHandsError, match="2개까지"):
        check_call(lookup(HWP_CONTROL, "GetTextFile"), "GetTextFile", ["TEXT", "", "extra"])


def test_only_plain_values_cross_into_the_page():
    with pytest.raises(ClaudeHandsError, match="문자열"):
        check_call(lookup(HWP_CONTROL, "GetFieldText"), "GetFieldText", [["제목"]])
    with pytest.raises(ClaudeHandsError, match="NaN"):
        check_call(lookup(HWP_CONTROL, "GetPageText"), "GetPageText", [float("nan")])


@pytest.mark.parametrize(
    "path",
    [r"\\server\share\a.hwp", "//server/share/a.hwp", "http://example.com/a.hwp",
     "file:///C:/a.hwp", r"a.hwp", r"..\a.hwp", ""],
)
def test_a_path_must_be_a_file_on_this_pc(path):
    # A network path or URL would carry the document off the machine.
    with pytest.raises(ClaudeHandsError):
        local_path(path)


def test_saving_over_an_existing_file_needs_to_be_asked_for(tmp_path):
    existing = tmp_path / "기안.hwp"
    existing.write_bytes(b"old")
    spec = lookup(HWP_CONTROL, "SaveAs")

    with pytest.raises(ClaudeHandsError, match="overwrite=True"):
        check_call(spec, "SaveAs", [str(existing), "HWP", ""])
    assert check_call(spec, "SaveAs", [str(existing), "HWP", ""], overwrite=True)[0] == str(existing)


def test_saving_into_a_folder_that_is_not_there_is_refused(tmp_path):
    with pytest.raises(ClaudeHandsError, match="폴더가 없습니다"):
        check_call(lookup(HWP_CONTROL, "SaveAs"), "SaveAs", [str(tmp_path / "없음" / "a.hwp"), "HWP", ""])


def test_saving_needs_a_path():
    with pytest.raises(ClaudeHandsError, match="경로가 필요합니다"):
        check_call(lookup(HWP_CONTROL, "SaveAs"), "SaveAs", [])


def test_a_file_to_insert_or_attach_must_exist(tmp_path):
    with pytest.raises(ClaudeHandsError, match="파일이 없습니다"):
        check_call(lookup(HSATTACH_CONTROL, "AddFile"), "AddFile", [str(tmp_path / "없음.pdf")])
    present = tmp_path / "붙임.pdf"
    present.write_bytes(b"%PDF")
    assert check_call(lookup(HSATTACH_CONTROL, "AddFile"), "AddFile", [str(present)]) == [str(present)]


# --------------------------------------------------------------------------
# The page-side script
# --------------------------------------------------------------------------


def test_text_cannot_end_the_string_it_is_carried_in():
    assert js_literal('a"b\\c\n가') == '"a\\"b\\\\c\\n\\uac00"'
    script = call_script("document.all[40]", "PutFieldText", lookup(HWP_CONTROL, "PutFieldText"),
                         ['제목"); alert(1); ("', "본문"], "claudeHandsCall1")
    assert script.isascii()
    assert 'c.PutFieldText("\\uc81c\\ubaa9\\"); alert(1); (\\"", "\\ubcf8\\ubb38")' in script


def test_a_property_is_read_not_called():
    script = call_script("document.all[40]", "PageCount", lookup(HWP_CONTROL, "PageCount"), [], "s")
    assert "r = c.PageCount;" in script


@pytest.mark.parametrize(
    "raw, value",
    [("string\x1f가나", "가나"), ("boolean\x1ftrue", True), ("boolean\x1ffalse", False),
     ("number\x1f3", 3), ("number\x1f1.5", 1.5), ("undefined\x1f", None), ("object\x1f", None)],
)
def test_answers_come_back_as_their_own_types(raw, value):
    assert decode(raw) == value


def test_an_object_answer_is_named_not_mistaken_for_text():
    assert "돌려줄 수 없는" in decode("object\x1f[object]")


def test_the_control_refusing_is_an_error():
    with pytest.raises(ControlCallError, match="형식이 올바르지"):
        decode("error\x1f형식이 올바르지 않습니다")


# --------------------------------------------------------------------------
# Found live (2026-11-05, 기안 창): line breaks and modal formats
# --------------------------------------------------------------------------


def test_put_field_text_turns_json_newlines_into_paragraph_breaks():
    # The 한글 control drops a bare \n; only \r\n makes a paragraph.
    checked = check_call(lookup(HWP_CONTROL, "PutFieldText"), "PutFieldText",
                         ["본문", "1. 관련\n2. 내용\r\n\n붙임"])
    assert checked == ["본문", "1. 관련\r\n2. 내용\r\n\r\n붙임"]


def test_put_field_text_leaves_single_line_text_alone():
    assert check_call(lookup(HWP_CONTROL, "PutFieldText"), "PutFieldText", ["제목", "한 줄"])[1] == "한 줄"


@pytest.mark.parametrize("fmt", ["TEXT", "HTML", "html", "", None])
def test_set_text_file_formats_that_open_a_modal_or_crash_are_refused(fmt):
    with pytest.raises(ClaudeHandsError, match="PutFieldText"):
        check_call(lookup(HWP_CONTROL, "SetTextFile"), "SetTextFile", ["가나다", fmt, "insertfile"])


@pytest.mark.parametrize("fmt", ["HWP", "HWPML2X", "hwpml2x"])
def test_set_text_file_formats_without_a_dialog_still_work(fmt):
    check_call(lookup(HWP_CONTROL, "SetTextFile"), "SetTextFile", ["<x/>", fmt, "insertfile"])


# --------------------------------------------------------------------------
# Tables and text at the caret (2026-12-08)
# --------------------------------------------------------------------------


@pytest.mark.parametrize("action", ["TableRightCell", "TableLowerCell", "TableColBegin", "TableLeftCell"])
def test_moving_between_table_cells_may_run(action):
    check_call(lookup(HWP_CONTROL, "Run"), "Run", [action])


@pytest.mark.parametrize("action", ["TableCreate", "TableDeleteRow", "TableMergeCell"])
def test_table_actions_that_open_a_dialog_or_delete_stay_refused(action):
    with pytest.raises(ClaudeHandsError, match="허용하지 않습니다"):
        check_call(lookup(HWP_CONTROL, "Run"), "Run", [action])


def test_a_table_takes_its_size_from_the_cells():
    args = check_call(lookup(HWP_CONTROL, "InsertTable"), "InsertTable",
                      [None, None, "번호\t성명\n1\t홍길동\n"])
    assert args == [2, 2, "번호\t성명\n1\t홍길동"]


def test_a_table_can_be_larger_than_its_cells():
    args = check_call(lookup(HWP_CONTROL, "InsertTable"), "InsertTable", [5, 6, "번호\t내신구분"])
    assert args == [5, 6, "번호\t내신구분"]


def test_an_empty_table_needs_its_size():
    assert check_call(lookup(HWP_CONTROL, "InsertTable"), "InsertTable", [3, 6]) == [3, 6, ""]
    with pytest.raises(ClaudeHandsError, match="만들 수 없습니다"):
        check_call(lookup(HWP_CONTROL, "InsertTable"), "InsertTable", [])


@pytest.mark.parametrize("rows, cols", [(0, 3), (3, 0), (201, 3), (3, 31), (2.5, 3), (True, 3)])
def test_a_table_size_out_of_range_is_refused(rows, cols):
    with pytest.raises(ClaudeHandsError):
        check_call(lookup(HWP_CONTROL, "InsertTable"), "InsertTable", [rows, cols, None])


def test_cells_larger_than_the_table_are_refused():
    with pytest.raises(ClaudeHandsError, match="보다 큽니다"):
        check_call(lookup(HWP_CONTROL, "InsertTable"), "InsertTable", [1, 2, "가\t나\t다"])


def test_insert_text_normalises_line_breaks_and_refuses_nothing():
    args = check_call(lookup(HWP_CONTROL, "InsertText"), "InsertText", ["첫 줄\r\n둘째 줄"])
    assert args == ["첫 줄\n둘째 줄"]
    with pytest.raises(ClaudeHandsError, match="비어"):
        check_call(lookup(HWP_CONTROL, "InsertText"), "InsertText", ["  "])


def test_the_table_is_built_by_hactions_and_releases_a_selection_first():
    spec = lookup(HWP_CONTROL, "InsertTable")
    script = call_script("document.all[40]", "InsertTable", spec, [2, 3, "가\t나\t다"], "s")
    assert "CreateAction(id)" in script and "'TableCreate'" in script and "'InsertText'" in script
    assert script.index("c.Run('Cancel')") < script.index("act('TableCreate'")
    assert "c.InsertTable(" not in script  # the control has no such method
    assert "[2, 3, " + js_literal("가\t나\t다") + "]" in script


def test_what_the_body_must_hold_afterwards():
    assert lookup(HWP_CONTROL, "InsertTable").expect([2, 2, "번호\t\n1\t홍길동"]) == ["번호", "1", "홍길동"]
    assert lookup(HWP_CONTROL, "InsertText").expect(["가\n\n나"]) == ["가", "나"]


@pytest.mark.parametrize("method", ["Insert", "InsertDocument"])
def test_inserting_a_file_into_the_draft_is_withdrawn_with_the_reason(method):
    # 2026-12-08: both killed WXSClient on a real 기안 page.
    assert method not in HWP_CONTROL.methods
    with pytest.raises(ClaudeHandsError, match="WXSClient") as refused:
        lookup(HWP_CONTROL, method)
    assert "InsertTable" in str(refused.value) and "InsertText" in str(refused.value)


# --------------------------------------------------------------------------
# 어절 wrapping and hanging indents for numbered items (2026-12-22)
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    "line, prefix",
    [("1. 관련: 가나초", "1. "), ("  가. 대상", "  가. "), ("    1) 조회", "    1) "), ("가) 나", "가) "),
     ("(1) 다", "(1) "), ("(가) 라", "(가) "), ("① 마", "① "), ("12. 바", "12. "),
     ("붙임  1. 계획서 1부.", "붙임  1. "), ("1. 2026. 12. 1.부터", "1. "), ("1.\u3000사", "1.\u3000")],
)
def test_the_hanging_indent_starts_at_the_items_first_letter(line, prefix):
    # The same source runs in the page as a JScript literal.
    assert re.match(HWP_ITEM_PREFIX, line).group(0) == prefix


@pytest.mark.parametrize(
    "line",
    ["", "   ", "번호 없는 문단", "2026. 12. 1.(화) 시행", "12. 1.(화) 시행", "1.5배", "1.", "1. ", "간. 나", "- 항목",
     "붙임  계획서 1부."],
)
def test_what_is_not_a_numbered_item_gets_no_indent(line):
    assert re.match(HWP_ITEM_PREFIX, line) is None


def test_format_items_uses_two_fixed_steps_and_never_types_or_deletes():
    spec = lookup(HWP_CONTROL, "FormatItems")
    script = call_script("document.all[40]", "FormatItems", spec, check_call(spec, "FormatItems", ["본문"]), "s")
    assert script.isascii() and "c.FormatItems(" not in script
    assert set(re.findall(r"CreateAction\('(\w+)'\)", script)) == {"ParagraphShape"}
    assert set(re.findall(r"SetItem\('(\w+)', (\w+)\)", script)) == {("BreakNonLatinWord", "0")}
    assert set(re.findall(r"c\.Run\('(\w+)'\)", script)) == {
        "Cancel", "MoveSelParaEnd", "ParagraphShapeIndentAtCaret"}
    # The break unit changes how far 양쪽 맞춤 stretches the line, so it is first.
    assert script.index("shape(true)") < script.index("ParagraphShapeIndentAtCaret")
    # A read-only document is left before anything is touched.
    assert script.index("'readonly'") < script.index("MoveToField")


def test_format_items_takes_one_field_or_the_caret():
    spec = lookup(HWP_CONTROL, "FormatItems")
    assert check_call(spec, "FormatItems", []) == [None]
    assert check_call(spec, "FormatItems", ["본문"]) == ["본문"]
    for bad in ("", "  ", 3, True, "본문\x02제목"):
        with pytest.raises(ClaudeHandsError, match="누름틀 이름 하나"):
            check_call(spec, "FormatItems", [bad])


@pytest.mark.parametrize("action", ["ParagraphShape", "ParagraphShapeIndentAtCaret", "ParagraphShapeAlignCenter"])
def test_paragraph_shape_through_run_points_at_format_items(action):
    with pytest.raises(ClaudeHandsError, match="FormatItems"):
        check_call(lookup(HWP_CONTROL, "Run"), "Run", [action])


@pytest.mark.parametrize(
    "answer, ok, says",
    [("done|7|5|", True, "번호 항목 5개"), ("done|7|5|3,4", False, "3,4번째"), ("readonly", False, "읽기 전용"),
     ("nofield", False, "누름틀이 없습니다"), ("toomany", False, "넘어"), (None, False, "알 수 없습니다")],
)
def test_format_items_reports_what_read_back(answer, ok, says):
    worked, detail = lookup(HWP_CONTROL, "FormatItems").confirm(answer)
    assert worked is ok and says in detail
