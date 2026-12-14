"""A window run as administrator: read it, and refuse what Windows would drop."""

import asyncio
import os
import sys

import pytest

from claude_hands.session import SessionManager
from claude_hands.win32 import integrity
from claude_hands.win32.integrity import HIGH, MEDIUM, SYSTEM, UipiBlockedError

from test_session import make_session


def test_level_names():
    assert integrity.level_name(MEDIUM) == "일반"
    assert integrity.level_name(HIGH) == "관리자"
    assert integrity.level_name(HIGH + 0x100) == "관리자"  # HIGH_PLUS is still high
    assert integrity.level_name(SYSTEM) == "시스템"
    assert integrity.level_name(None) == "알 수 없음"


def test_only_a_higher_level_blocks(monkeypatch):
    monkeypatch.setattr(integrity, "own_integrity", lambda: MEDIUM)
    levels = {1: HIGH, 2: MEDIUM, 3: None}
    monkeypatch.setattr(integrity, "process_integrity", lambda pid: levels[pid])

    assert integrity.blocked(1) is True
    assert integrity.blocked(2) is False
    # Unknown is not a reason to refuse: the action's own result still speaks.
    assert integrity.blocked(3) is False


def test_an_elevated_claude_hands_is_not_blocked(monkeypatch):
    monkeypatch.setattr(integrity, "own_integrity", lambda: HIGH)
    monkeypatch.setattr(integrity, "process_integrity", lambda pid: HIGH)
    assert integrity.blocked(1) is False


def test_the_explanation_says_what_still_works_and_how_to_unblock(monkeypatch):
    monkeypatch.setattr(integrity, "own_integrity", lambda: MEDIUM)
    text = integrity.explain("gsisumain.dll")
    assert "gsisumain.dll" in text and "관리자 권한" in text
    assert "snapshot" in text and "read_text" in text
    assert "누르기" in text and "창 그림" in text


@pytest.mark.skipif(sys.platform != "win32", reason="reads a real token")
def test_this_process_has_a_level():
    assert integrity.process_integrity(os.getpid()) in {MEDIUM, HIGH, MEDIUM + 0x100, SYSTEM}


def test_the_session_refuses_and_remembers_per_process(monkeypatch):
    calls = []

    def fake_blocked(pid):
        calls.append(pid)
        return True

    monkeypatch.setattr(integrity, "blocked", fake_blocked)
    session = make_session()
    with pytest.raises(UipiBlockedError, match="관리자 권한"):
        session.require_reachable()
    assert session.uipi_blocked() is True
    assert calls == [999]  # asked once for this pid

    session.info.pid = 1000  # the program restarted under a new pid
    session.uipi_blocked()
    assert calls == [999, 1000]


def test_auto_reads_a_blocked_window_with_window_messages(monkeypatch):
    import claude_hands.session as module

    monkeypatch.setattr(integrity, "blocked", lambda pid: True)
    seen = {}

    def fake_win32_tree(hwnd, **kw):
        seen["hwnd"] = hwnd
        from claude_hands.elements import NodeInfo

        return NodeInfo(role="window", name="교육과정 편제")

    import claude_hands.win32.controls as controls
    monkeypatch.setattr(controls, "build_win32_tree", fake_win32_tree)
    session = make_session()
    session._build_tree(module.SnapshotOptions())

    assert session.active_engine == "win32" and seen["hwnd"] == 1234
    assert "관리자 권한" in session.engine_note


def test_a_fixed_engine_is_left_alone(monkeypatch):
    import claude_hands.session as module

    monkeypatch.setattr(integrity, "blocked", lambda pid: True)
    import claude_hands.win32.controls as controls
    monkeypatch.setattr(controls, "build_win32_tree", lambda hwnd, **kw: "win32")
    session = make_session()
    session.engine = "win32"
    assert session._build_tree(module.SnapshotOptions()) == "win32"


server = pytest.importorskip("claude_hands.server", reason="mcp SDK not installed")


@pytest.mark.parametrize(
    "call",
    [
        lambda: server.click_element(ref="e1", hwnd=1234),
        lambda: server.type_text(ref="e1", text="1", hwnd=1234),
        lambda: server.press_keys(keys="enter", hwnd=1234),
        lambda: server.scroll(hwnd=1234),
        lambda: server.set_element_state(ref="e1", action="toggle", hwnd=1234),
        lambda: server.menu_select(path="파일>저장", hwnd=1234),
        lambda: server.control_window(action="close", hwnd=1234),
    ],
)
def test_every_acting_tool_refuses_before_sending(monkeypatch, call):
    session = make_session()
    monkeypatch.setattr(server, "READ_ONLY", False)
    monkeypatch.setattr(server, "_session", lambda hwnd=None: session)
    monkeypatch.setattr(integrity, "blocked", lambda pid: True)
    monkeypatch.setattr(server, "_on_user_desktop", lambda func, *a, **k: func(*a, **k))

    def must_not_run(*args, **kwargs):  # pragma: no cover - the point
        raise AssertionError("the action reached the window")

    for name in ("click", "type_text", "press_keys", "scroll", "toggle", "menu_select"):
        monkeypatch.setattr(server._actions, name, must_not_run)
    monkeypatch.setattr(server, "close_window", must_not_run)

    answer = asyncio.run(call())
    assert answer.startswith("오류:") and "관리자 권한" in answer


def test_attach_says_so_up_front(monkeypatch):
    session = make_session()
    monkeypatch.setattr(integrity, "blocked", lambda pid: True)
    monkeypatch.setattr(server, "_on_user_desktop", lambda func, *a, **k: func(*a, **k))

    class Manager:
        def attach(self, **kw):
            return session

    monkeypatch.setattr(server, "manager", lambda: Manager())
    monkeypatch.setattr(session, "refresh_info", lambda: session.info)
    monkeypatch.setattr(server, "_is_web_window", lambda hwnd: False)

    answer = asyncio.run(server.attach_window(hwnd=1234))
    assert "주의:" in answer and "글자 읽기" in answer


def test_manager_is_unchanged_for_reachable_windows(monkeypatch):
    import claude_hands.session as module

    info = make_session().info
    monkeypatch.setattr(module, "find_window", lambda **kw: info)
    monkeypatch.setattr(integrity, "blocked", lambda pid: False)
    session = SessionManager().attach(hwnd=info.hwnd)
    session.require_reachable()  # does not raise
