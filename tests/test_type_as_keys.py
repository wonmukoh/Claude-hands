"""type_text(as_keys=True): one character at a time, as key messages.

스쿨마스터 2027's 시수 boxes show a number set by WM_SETTEXT but leave the
totals beside them alone until a digit is typed, and they swallow every key
that is not a digit — including End (measured 2026-12-14).
"""

from __future__ import annotations

import sys

import pytest

from claude_hands import actions
from claude_hands.actions import ActionFailedError
from claude_hands.elements import NodeInfo
from claude_hands.win32.windows import Rect

from test_action_chains import FakeElement, FakePattern, make_session, rec  # noqa: F401

windows_only = pytest.mark.skipif(sys.platform != "win32", reason="Win32 edit control")


def edit(hwnd=4242, class_name="WindowsForms10.EDIT.app.0.141b42a_r8_ad1", value="10"):
    return NodeInfo(role="edit", name="", value=value, patterns=("value",),
                    rect=Rect(260, 370, 290, 389), hwnd=hwnd, class_name=class_name)


@pytest.fixture
def typed(monkeypatch):
    """Stand-in edit box: records what type_as_keys was asked to do."""

    box = {"text": "10", "calls": []}

    def fake_type(hwnd, text, *, clear):
        box["calls"].append((hwnd, text, clear))
        box["text"] = text if clear else box["text"] + text

    monkeypatch.setattr(actions, "type_as_keys", fake_type)
    monkeypatch.setattr(actions, "control_text", lambda hwnd: box["text"])
    return box


def test_as_keys_types_into_the_edit_window_not_through_set_value(rec, typed):
    node = edit()
    value = FakePattern(CurrentIsReadOnly=False)
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    result = actions.type_text(session, "e1", "11", as_keys=True)

    assert typed["calls"] == [(4242, "11", True)]
    assert value.calls == []
    assert result.strategy == "message:WM_KEYDOWN+WM_CHAR+WM_KEYUP"
    assert "'11'" in result.detail


def test_as_keys_appends_when_clear_is_false(rec, typed):
    node = edit()
    session = make_session({"e1": (node, FakeElement(node, {}))})

    actions.type_text(session, "e1", "5", clear=False, as_keys=True)

    assert typed["calls"] == [(4242, "5", False)]
    assert typed["text"] == "105"


def test_as_keys_says_so_when_the_program_filtered_keys(rec, monkeypatch):
    node = edit()
    session = make_session({"e1": (node, FakeElement(node, {}))})
    monkeypatch.setattr(actions, "type_as_keys", lambda hwnd, text, *, clear: None)
    monkeypatch.setattr(actions, "control_text", lambda hwnd: "1")

    with pytest.raises(ActionFailedError, match="걸러"):
        actions.type_text(session, "e1", "1a", as_keys=True)


@pytest.mark.parametrize("node", [
    NodeInfo(role="edit", name="창 없는 칸", hwnd=0),
    NodeInfo(role="button", name="저 장", hwnd=99, class_name="WindowsForms10.BUTTON"),
    NodeInfo(role="edit", name="다른 종류", hwnd=99, class_name="Internet Explorer_Server"),
])
def test_as_keys_refuses_what_is_not_an_edit_window(rec, typed, node):
    session = make_session({"e1": (node, FakeElement(node, {}))})

    with pytest.raises(ActionFailedError, match="키로 넣을 수 없습니다"):
        actions.type_text(session, "e1", "1", as_keys=True)
    assert typed["calls"] == []


# --------------------------------------------------------------------------
# The real thing: an EDIT control owned by another thread
# --------------------------------------------------------------------------


@pytest.fixture
def real_edit():
    import ctypes
    from ctypes import wintypes

    from claude_hands.uia.core import UiaWorker

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.CreateWindowExW.restype = wintypes.HWND
    user32.CreateWindowExW.argtypes = [
        wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD,
        ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
        wintypes.HWND, wintypes.HMENU, wintypes.HINSTANCE, wintypes.LPVOID,
    ]
    user32.DestroyWindow.argtypes = [wintypes.HWND]

    worker = UiaWorker(name="test-edit", apartment="sta")
    hwnd = worker.call(lambda: user32.CreateWindowExW(
        0, "EDIT", "1", 0, 0, 0, 80, 20, None, None, None, None))
    assert hwnd
    try:
        yield hwnd
    finally:
        worker.call(lambda: user32.DestroyWindow(hwnd))
        worker.close()


@windows_only
def test_keys_land_after_the_existing_text_once_each(real_edit):
    from claude_hands.win32.controls import control_text
    from claude_hands.win32.input import type_as_keys

    # The caret starts at 0 in a fresh edit; End would be the obvious fix and
    # is exactly what 스쿨마스터 swallowed. Typing "0" must give "10", not "01",
    # and the sent WM_KEYDOWN must not turn into a second "0".
    type_as_keys(real_edit, "0", clear=False)
    assert control_text(real_edit) == "10"


@windows_only
def test_keys_replace_when_clearing(real_edit):
    from claude_hands.win32.controls import control_text
    from claude_hands.win32.input import type_as_keys

    type_as_keys(real_edit, "128", clear=True)
    assert control_text(real_edit) == "128"


@windows_only
def test_korean_goes_in_as_characters(real_edit):
    from claude_hands.win32.controls import control_text
    from claude_hands.win32.input import char_virtual_key, type_as_keys

    assert char_virtual_key("가") == 0
    assert char_virtual_key("7") == ord("7")
    type_as_keys(real_edit, "학교자율 A", clear=True)
    assert control_text(real_edit) == "학교자율 A"
