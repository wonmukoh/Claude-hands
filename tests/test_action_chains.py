"""Drive the action layer against fake UIA elements.

This exercises everything below the COM boundary for real: which strategy each
action picks, in what order, what it falls back to when a pattern refuses, and
what actually gets posted to the window. Only the ctypes/COM calls themselves
are stubbed, so a wrong decision here is a wrong decision on Windows too.
"""

from __future__ import annotations

import pytest

from claude_hands import actions
from claude_hands.actions import ActionFailedError
from claude_hands.elements import NodeInfo
from claude_hands.session import WindowSession
from claude_hands.win32.windows import Rect, WindowInfo


# --------------------------------------------------------------------------
# Fakes
# --------------------------------------------------------------------------


class FakePattern:
    """Records calls; can be told to fail to force the next strategy."""

    def __init__(self, **state):
        self.calls: list[tuple] = []
        self.fail_on: set[str] = set()
        self.__dict__.update(state)

    def _record(self, name, *args):
        self.calls.append((name,) + args)
        if name in self.fail_on:
            raise RuntimeError(f"{name} refused")

    def Invoke(self):
        self._record("Invoke")

    def Toggle(self):
        self._record("Toggle")
        self.CurrentToggleState = 0 if getattr(self, "CurrentToggleState", 0) else 1

    def Select(self):
        self._record("Select")

    def AddToSelection(self):
        self._record("AddToSelection")

    def Expand(self):
        self._record("Expand")
        self.CurrentExpandCollapseState = 1

    def Collapse(self):
        self._record("Collapse")
        self.CurrentExpandCollapseState = 0

    def DoDefaultAction(self):
        self._record("DoDefaultAction")

    def SetValue(self, value):
        self._record("SetValue", value)
        self.CurrentValue = value

    def Scroll(self, horizontal, vertical):
        self._record("Scroll", horizontal, vertical)

    def SetScrollPercent(self, horizontal, vertical):
        self._record("SetScrollPercent", horizontal, vertical)

    def ScrollIntoView(self):
        self._record("ScrollIntoView")


class FakeElement:
    """Duck-types the bits of UiaElement that actions.py touches."""

    def __init__(self, node: NodeInfo, patterns: dict[str, FakePattern] | None = None,
                 live_rect: Rect | None = None):
        self.node = node
        self.patterns = patterns or {}
        self._live_rect = live_rect or node.rect
        self.focus_calls = 0
        self.com = self

    def pattern(self, key):
        return self.patterns.get(key)

    def refresh(self):
        return self

    @property
    def rect(self):
        return self._live_rect

    @property
    def name(self):
        return self.node.name

    @property
    def enabled(self):
        return self.node.enabled

    def value(self):
        return self.node.value

    def SetFocus(self):
        self.focus_calls += 1


class Recorder:
    """Captures what would have gone out over Win32."""

    def __init__(self):
        self.clicks: list[dict] = []
        self.scrolls: list[dict] = []
        self.keys: list[tuple[int, str]] = []
        self.chars: list[tuple[int, str]] = []
        self.set_texts: list[tuple[int, str]] = []
        self.set_text_result = True


@pytest.fixture
def rec(monkeypatch):
    recorder = Recorder()

    monkeypatch.setattr(actions, "_call", lambda element, func, *a, _timeout=None, **k: func(*a, **k))
    monkeypatch.setattr(actions, "deepest_child_at", lambda hwnd, x, y: hwnd + 1)

    def fake_click(top, x, y, *, button="left", double=False, modifiers=(), target_hwnd=None):
        recorder.clicks.append(
            {"top": top, "x": x, "y": y, "button": button,
             "double": double, "modifiers": modifiers, "target": target_hwnd}
        )
        return target_hwnd or top

    def fake_scroll(top, x, y, *, clicks=3, horizontal=False, target_hwnd=None):
        recorder.scrolls.append(
            {"top": top, "x": x, "y": y, "clicks": clicks, "horizontal": horizontal}
        )
        return target_hwnd or top

    def fake_keys(hwnd, spec, **kwargs):
        recorder.keys.append((hwnd, spec))
        return [spec]

    def fake_chars(hwnd, text, **kwargs):
        recorder.chars.append((hwnd, text))

    def fake_set_text(hwnd, text, **kwargs):
        recorder.set_texts.append((hwnd, text))
        return recorder.set_text_result

    monkeypatch.setattr(actions, "click_at_screen_point", fake_click)
    monkeypatch.setattr(actions, "scroll_at_screen_point", fake_scroll)
    monkeypatch.setattr(actions, "send_keys", fake_keys)
    monkeypatch.setattr(actions, "send_text_chars", fake_chars)
    monkeypatch.setattr(actions, "set_window_text", fake_set_text)

    class FakeModule:
        ScrollAmount_SmallIncrement = 4
        ScrollAmount_SmallDecrement = 1
        ScrollAmount_NoAmount = 2
        ScrollPatternNoScroll = -1
        # deliberately no IUIAutomationElement3 → context menu is unavailable

    import claude_hands.uia.core as core

    monkeypatch.setattr(core, "get_automation", lambda: (FakeModule, object()))
    return recorder


def make_session(nodes: dict[str, tuple[NodeInfo, FakeElement]], hwnd: int = 1000) -> WindowSession:
    info = WindowInfo(
        hwnd=hwnd, title="시험 창", class_name="Test", pid=1, process="test.exe",
        rect=Rect(0, 0, 800, 600), minimized=True, maximized=False, visible=False,
    )
    session = WindowSession(hwnd=hwnd, info=info)
    root = NodeInfo(role="window", name="시험 창")
    for ref, (node, element) in nodes.items():
        node.ref = ref
        session.refs[ref] = node
        session.elements[id(node)] = element
        root.children.append(node)
    session.tree = root
    return session


def button(name="저장", hwnd=0, **kw):
    return NodeInfo(role="button", name=name, patterns=("invoke",),
                    rect=Rect(100, 200, 180, 228), hwnd=hwnd, **kw)


# --------------------------------------------------------------------------
# click
# --------------------------------------------------------------------------


def test_button_click_uses_uia_invoke_and_posts_nothing(rec):
    node = button()
    invoke = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    result = actions.click(session, "e1")

    assert result.ok and result.strategy == "uia:invoke"
    assert invoke.calls == [("Invoke",)]
    assert rec.clicks == []  # no synthetic click was needed


def test_checkbox_click_prefers_toggle_over_invoke(rec):
    node = NodeInfo(role="checkbox", name="쪽 번호", patterns=("toggle", "invoke"),
                    toggle_state="off", rect=Rect(10, 10, 60, 30))
    toggle, invoke = FakePattern(CurrentToggleState=0), FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"toggle": toggle, "invoke": invoke}))})

    result = actions.click(session, "e1")

    assert result.strategy == "uia:toggle"
    assert toggle.calls == [("Toggle",)]
    assert invoke.calls == []


def test_listitem_click_prefers_selection(rec):
    node = NodeInfo(role="listitem", name="슬라이드 3", patterns=("selectionitem", "invoke"),
                    rect=Rect(0, 0, 100, 40))
    selection, invoke = FakePattern(), FakePattern()
    session = make_session(
        {"e1": (node, FakeElement(node, {"selectionitem": selection, "invoke": invoke}))}
    )

    result = actions.click(session, "e1")

    assert result.strategy == "uia:select"
    assert selection.calls == [("Select",)]


def test_click_falls_through_invoke_to_legacy_then_message(rec):
    node = button()
    invoke = FakePattern()
    invoke.fail_on = {"Invoke"}
    legacy = FakePattern()
    legacy.fail_on = {"DoDefaultAction"}
    session = make_session(
        {"e1": (node, FakeElement(node, {"invoke": invoke, "legacy": legacy}))}
    )

    result = actions.click(session, "e1")

    assert result.strategy == "message:click"
    assert [a.split("(")[0] for a in result.attempts] == [
        "uia:invoke", "uia:legacy-default-action", "message:click",
    ]
    assert "실패" in result.attempts[0]
    assert rec.clicks[0]["x"] == 140 and rec.clicks[0]["y"] == 214  # element centre


def test_click_with_no_patterns_goes_straight_to_messages(rec):
    node = NodeInfo(role="custom", name="캔버스", rect=Rect(0, 0, 100, 100))
    session = make_session({"e1": (node, FakeElement(node))})

    result = actions.click(session, "e1")

    assert result.strategy == "message:click"
    assert rec.clicks[0]["target"] == 1001  # deepest child under the point


def test_a_document_rectangle_is_never_clicked_as_a_screen_position(rec):
    """The Office engine reports where a shape sits on the slide, in points.

    Handing that to the coordinate fallback presses whatever occupies those
    desktop pixels — quite possibly a different program. Refusing is the only
    safe answer, since there is nothing to convert it with.
    """

    node = NodeInfo(
        role="edit",
        name="TextBox 4",
        rect=Rect(36, 212, 684, 266),
        rect_space="document",
    )
    session = make_session({"e1": (node, FakeElement(node))})

    with pytest.raises(ActionFailedError, match="화면 좌표가 없어"):
        actions.click(session, "e1")

    assert rec.clicks == [], "한 번도 누르지 않아야 합니다"


def test_a_document_element_with_a_working_pattern_still_clicks(rec):
    """The guard is on the coordinate fallback, not on the element."""

    node = NodeInfo(
        role="button", name="확인", rect=Rect(0, 0, 50, 20), rect_space="document"
    )
    invoke = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    assert actions.click(session, "e1").strategy == "uia:invoke"
    assert invoke.calls == [("Invoke",)]


def test_screen_is_the_default_so_ordinary_elements_are_unaffected():
    assert NodeInfo(role="button", name="확인").rect_space == "screen"


def test_click_uses_the_live_rect_not_the_snapshot_rect(rec):
    """A slide that scrolled since the snapshot must not be clicked at stale coords."""

    node = NodeInfo(role="custom", name="슬라이드", rect=Rect(0, 0, 100, 100))
    element = FakeElement(node, live_rect=Rect(0, 500, 100, 600))
    session = make_session({"e1": (node, element)})

    actions.click(session, "e1")

    assert (rec.clicks[0]["x"], rec.clicks[0]["y"]) == (50, 550)


def test_double_click_skips_the_pattern_chain(rec):
    node = button()
    invoke = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    result = actions.click(session, "e1", double=True)

    assert result.strategy == "message:click"
    assert invoke.calls == []
    assert rec.clicks[0]["double"] is True


def test_modifier_click_skips_the_pattern_chain(rec):
    node = button()
    invoke = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    actions.click(session, "e1", modifiers=("ctrl",))

    assert invoke.calls == []
    assert rec.clicks[0]["modifiers"] == ("ctrl",)


def test_right_click_falls_back_to_messages_when_uia_cannot(rec):
    node = button()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": FakePattern()}))})

    result = actions.click(session, "e1", button="right")

    assert result.strategy == "message:click"
    assert rec.clicks[0]["button"] == "right"


def test_click_scrolls_the_element_into_view_first(rec):
    node = NodeInfo(role="listitem", name="슬라이드 40", rect=Rect(0, 0, 100, 40))
    scroll_item = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"scrollitem": scroll_item}))})

    actions.click(session, "e1")

    assert scroll_item.calls == [("ScrollIntoView",)]


def test_click_on_a_disabled_element_is_refused(rec):
    node = button(enabled=False)
    session = make_session({"e1": (node, FakeElement(node, {"invoke": FakePattern()}))})

    with pytest.raises(ActionFailedError, match="비활성"):
        actions.click(session, "e1")


def test_force_message_bypasses_uia(rec):
    node = button()
    invoke = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    result = actions.click(session, "e1", force_message=True)

    assert result.strategy == "message:click"
    assert invoke.calls == []


# --------------------------------------------------------------------------
# type_text
# --------------------------------------------------------------------------


def edit(name="제목 텍스트 상자", value="", hwnd=0):
    return NodeInfo(role="edit", name=name, value=value, patterns=("value",),
                    rect=Rect(50, 50, 400, 90), hwnd=hwnd)


def test_type_uses_set_value_and_never_touches_the_keyboard(rec):
    node = edit()
    value = FakePattern(CurrentIsReadOnly=False)
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    result = actions.type_text(session, "e1", "2026 학년도 운영 계획")

    assert result.strategy == "uia:value.SetValue"
    assert value.calls == [("SetValue", "2026 학년도 운영 계획")]
    assert rec.chars == [] and rec.keys == []


def test_type_appends_when_clear_is_false(rec):
    node = edit(value="기존 내용")
    value = FakePattern(CurrentIsReadOnly=False)
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    actions.type_text(session, "e1", " 추가", clear=False)

    assert value.calls == [("SetValue", "기존 내용 추가")]


def test_type_with_submit_sends_enter(rec):
    node = edit(hwnd=77)
    value = FakePattern(CurrentIsReadOnly=False)
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    actions.type_text(session, "e1", "제목", submit=True)

    assert rec.keys == [(77, "enter")]


class SilentPattern(FakePattern):
    """Accepts a write and keeps its old value — what a button does."""

    def SetValue(self, value):
        self.calls.append(("SetValue", value))


def test_a_write_that_did_nothing_is_not_reported_as_done(rec):
    """Measured: legacy.SetValue answered 입력 완료 and changed nothing.

    A set that returns without raising has not necessarily done anything, and
    text is one of the few things that can be checked afterwards.
    """

    node = edit(hwnd=42)
    legacy = SilentPattern(CurrentValue="")
    session = make_session({"e1": (node, FakeElement(node, {"legacy": legacy}))})

    result = actions.type_text(session, "e1", "시험문자열")

    assert legacy.calls == [("SetValue", "시험문자열")], "시도는 했어야 합니다"
    assert result.strategy != "uia:legacy.SetValue"
    assert result.strategy == "message:WM_SETTEXT", "먹히는 방법으로 내려가야 합니다"
    assert any("legacy.SetValue(실패" in a for a in result.attempts)


def test_typing_into_something_that_is_not_a_text_box_is_refused(rec):
    """WM_SETTEXT on a button renames it — a visible change nobody asked for.

    Measured on a real window: typing into a button quietly relabelled it and
    reported success. Every remaining route either does that or sends keys the
    control ignores, so the element is simply the wrong target.
    """

    node = NodeInfo(role="button", name="대화상자 열기", rect=Rect(0, 0, 100, 20), hwnd=42)
    legacy = SilentPattern(CurrentValue="")
    session = make_session({"e1": (node, FakeElement(node, {"legacy": legacy}))})

    with pytest.raises(ActionFailedError, match="글자를 담는 요소가 아닙니다"):
        actions.type_text(session, "e1", "시험문자열")

    assert rec.set_texts == [], "이름을 바꿔 놓고 오면 안 됩니다"
    assert rec.chars == []


def test_the_refusal_names_the_tool_that_would_have_worked(rec):
    node = NodeInfo(role="checkbox", name="알림 받기", rect=Rect(0, 0, 100, 20), hwnd=9)
    session = make_session({"e1": (node, FakeElement(node))})

    with pytest.raises(ActionFailedError) as caught:
        actions.type_text(session, "e1", "켜기")
    assert "set_element_state" in str(caught.value)


def test_a_silent_value_pattern_also_falls_through(rec):
    node = edit(hwnd=42)
    value = SilentPattern(CurrentIsReadOnly=False, CurrentValue="")
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    result = actions.type_text(session, "e1", "내용")

    assert result.strategy == "message:WM_SETTEXT"
    assert rec.set_texts == [(42, "내용")]


def test_a_control_that_reformats_what_it_was_given_still_counts(rec):
    """A field that trims or truncates did take the write."""

    class TruncatingPattern(FakePattern):
        def SetValue(self, value):
            self.calls.append(("SetValue", value))
            self.CurrentValue = value[:3]

    node = edit(hwnd=42)
    value = TruncatingPattern(CurrentIsReadOnly=False, CurrentValue="")
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    assert actions.type_text(session, "e1", "긴 문자열").strategy == "uia:value.SetValue"


def test_a_control_that_will_not_report_its_value_is_given_the_benefit(rec):
    """Unverifiable is not the same as failed; refusing those breaks working calls."""

    class UnreadablePattern(FakePattern):
        def SetValue(self, value):
            self.calls.append(("SetValue", value))

        @property
        def CurrentValue(self):
            raise RuntimeError("이 컨트롤은 값을 알려주지 않습니다")

    node = edit(hwnd=42)
    session = make_session(
        {"e1": (node, FakeElement(node, {"value": UnreadablePattern(CurrentIsReadOnly=False)}))}
    )

    assert actions.type_text(session, "e1", "내용").strategy == "uia:value.SetValue"
    assert rec.set_texts == [], "먹혔다고 봤으면 WM_SETTEXT 까지 갈 이유가 없습니다"


def test_a_read_only_field_is_not_written_by_another_route(rec):
    # WM_SETTEXT ignores ES_READONLY, so falling through to it overwrote a
    # field the program had locked — a computed total, say — and called it done.
    node = edit(hwnd=42)
    value = FakePattern(CurrentIsReadOnly=True)
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    with pytest.raises(actions.ReadOnlyFieldError):
        actions.type_text(session, "e1", "내용")
    assert rec.set_texts == []
    assert not any(call[0] == "SetValue" for call in value.calls)


def test_appending_text_that_never_landed_is_a_failure(rec):
    # "abc" + "def" reads back "abc", which is inside "abcdef": the old
    # containment check called that a success.
    node = edit(hwnd=0)
    value = FakePattern(CurrentValue="abc")
    value.SetValue = lambda v: value.calls.append(("SetValue", v))  # takes nothing
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    with pytest.raises(ActionFailedError):
        actions.type_text(session, "e1", "def", clear=False)


def test_appending_builds_on_the_live_value_not_the_snapshot(rec):
    node = edit(hwnd=0)
    node.value = "옛값"
    value = FakePattern(CurrentValue="지금값")
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    actions.type_text(session, "e1", "+", clear=False)

    assert ("SetValue", "지금값+") in value.calls


def test_submit_without_a_window_of_its_own_is_refused_before_typing(rec):
    # Its Enter would go to the dialog around it and press the default button.
    node = edit(hwnd=0)
    value = FakePattern(CurrentValue="")
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    with pytest.raises(ActionFailedError, match="submit"):
        actions.type_text(session, "e1", "검색어", submit=True)
    assert value.calls == [] and rec.keys == []


def test_last_resort_typing_focuses_then_sends_characters(rec):
    node = NodeInfo(role="edit", name="주소", rect=Rect(0, 0, 100, 20), hwnd=55)
    element = FakeElement(node)
    session = make_session({"e1": (node, element)})
    rec.set_text_result = False

    result = actions.type_text(session, "e1", "안녕", allow_focus=True)

    assert result.strategy == "focus+message:WM_CHAR"
    assert element.focus_calls == 1
    assert rec.chars == [(55, "안녕")]
    assert [spec for _hwnd, spec in rec.keys] == ["ctrl+a", "delete"]
    assert "포커스" in result.detail  # the caller is told focus was needed


def test_typing_does_not_take_focus_unless_it_was_asked_to(rec):
    """The default has to be no.

    Taking focus interrupts whatever the person is typing and pulls the window
    forward, which is contract 2. This defaulted to yes while the README said
    "only when explicitly allowed", so any control without a value pattern
    quietly grabbed the user's keyboard mid-sentence.
    """

    node = NodeInfo(role="edit", name="주소", rect=Rect(0, 0, 100, 20), hwnd=55)
    element = FakeElement(node)
    session = make_session({"e1": (node, element)})
    rec.set_text_result = False

    with pytest.raises(ActionFailedError, match="allow_focus"):
        actions.type_text(session, "e1", "안녕")

    assert element.focus_calls == 0, "거절했으면 포커스를 건드리지 않아야 합니다"
    assert rec.chars == [], "거절했으면 한 글자도 보내지 않아야 합니다"


def test_typing_can_refuse_to_take_focus(rec):
    node = NodeInfo(role="edit", name="주소", rect=Rect(0, 0, 100, 20), hwnd=0)
    session = make_session({"e1": (node, FakeElement(node))})

    with pytest.raises(ActionFailedError, match="allow_focus"):
        actions.type_text(session, "e1", "안녕", allow_focus=False)


# --------------------------------------------------------------------------
# toggle / expand / select
# --------------------------------------------------------------------------


def test_toggle_to_a_target_state_is_idempotent(rec):
    node = NodeInfo(role="checkbox", name="눈금자", patterns=("toggle",), toggle_state="on")
    pattern = FakePattern(CurrentToggleState=1)
    session = make_session({"e1": (node, FakeElement(node, {"toggle": pattern}))})

    result = actions.toggle(session, "e1", to=True)

    assert result.strategy == "noop"
    assert pattern.calls == []


def test_toggle_flips_when_the_state_differs(rec):
    node = NodeInfo(role="checkbox", name="눈금자", patterns=("toggle",), toggle_state="off")
    pattern = FakePattern(CurrentToggleState=0)
    session = make_session({"e1": (node, FakeElement(node, {"toggle": pattern}))})

    result = actions.toggle(session, "e1", to=True)

    assert pattern.calls == [("Toggle",)]
    assert "on" in result.detail


def test_expand_and_collapse(rec):
    node = NodeInfo(role="combobox", name="글꼴", patterns=("expandcollapse",))
    pattern = FakePattern(CurrentExpandCollapseState=0)
    session = make_session({"e1": (node, FakeElement(node, {"expandcollapse": pattern}))})

    actions.expand(session, "e1")
    actions.expand(session, "e1", collapse=True)

    assert [c[0] for c in pattern.calls] == ["Expand", "Collapse"]


def test_select_without_a_pattern_degrades_to_click(rec):
    node = NodeInfo(role="listitem", name="슬라이드 2", rect=Rect(0, 0, 80, 40))
    session = make_session({"e1": (node, FakeElement(node))})

    result = actions.select(session, "e1")

    assert result.action == "click"
    assert rec.clicks


# --------------------------------------------------------------------------
# scroll
# --------------------------------------------------------------------------


def scrollable(name="슬라이드 창"):
    return NodeInfo(role="pane", name=name, patterns=("scroll",), rect=Rect(0, 0, 400, 400))


def test_scroll_down_uses_the_increment_constant(rec):
    node = scrollable()
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"scroll": pattern}))})

    actions.scroll(session, ref="e1", direction="down", amount=2)

    # (horizontal=NoAmount, vertical=SmallIncrement) twice
    assert pattern.calls == [("Scroll", 2, 4), ("Scroll", 2, 4)]


def test_scroll_up_uses_the_decrement_constant(rec):
    node = scrollable()
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"scroll": pattern}))})

    actions.scroll(session, ref="e1", direction="up", amount=1)

    assert pattern.calls == [("Scroll", 2, 1)]


def test_scroll_right_moves_the_horizontal_axis(rec):
    node = scrollable()
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"scroll": pattern}))})

    actions.scroll(session, ref="e1", direction="right", amount=1)

    assert pattern.calls == [("Scroll", 4, 2)]


def test_scroll_to_percent(rec):
    node = scrollable()
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"scroll": pattern}))})

    actions.scroll(session, ref="e1", direction="down", to_percent=80)

    assert pattern.calls == [("SetScrollPercent", -1, 80.0)]


def test_wheel_fallback_signs_match_win32_conventions(rec):
    node = NodeInfo(role="pane", name="문서", rect=Rect(0, 0, 400, 400))
    session = make_session({"e1": (node, FakeElement(node))})

    actions.scroll(session, ref="e1", direction="down", amount=3)
    actions.scroll(session, ref="e1", direction="up", amount=3)
    actions.scroll(session, ref="e1", direction="right", amount=2)
    actions.scroll(session, ref="e1", direction="left", amount=2)

    assert [(s["clicks"], s["horizontal"]) for s in rec.scrolls] == [
        (-3, False),  # WM_MOUSEWHEEL: negative scrolls down
        (3, False),
        (2, True),    # WM_MOUSEHWHEEL: positive scrolls right
        (-2, True),
    ]


def test_scroll_rejects_a_bad_direction(rec):
    session = make_session({})
    with pytest.raises(ActionFailedError, match="up/down/left/right"):
        actions.scroll(session, direction="sideways")


# --------------------------------------------------------------------------
# keys
# --------------------------------------------------------------------------


def test_keys_go_to_the_window_by_default(rec):
    session = make_session({})
    actions.press_keys(session, "ctrl+s")
    assert rec.keys == [(1000, "ctrl+s")]


def test_keys_go_to_the_element_hwnd_when_a_ref_is_given(rec):
    node = edit(hwnd=321)
    session = make_session({"e1": (node, FakeElement(node))})

    actions.press_keys(session, "f5", ref="e1")

    assert rec.keys == [(321, "f5")]


def test_keys_repeat(rec):
    session = make_session({})
    actions.press_keys(session, "down", repeat=3)
    assert len(rec.keys) == 3


def test_a_shortcut_says_its_modifier_will_not_reach_the_app(rec):
    """An accelerator table reads the physical keyboard; posting never touches it.

    The keys are still sent — some windows handle WM_KEYDOWN themselves — but
    "완료" on its own would read as "the file was saved".
    """

    session = make_session({})
    result = actions.press_keys(session, "ctrl+s")

    assert result.ok, "보내기는 보냅니다"
    assert "ctrl" in result.warning
    assert "menu_select" in result.warning
    assert "주의" in result.describe()


def test_the_warning_names_every_modifier_that_will_be_ignored(rec):
    result = actions.press_keys(make_session({}), "ctrl+shift+n")
    assert "ctrl" in result.warning and "shift" in result.warning


def test_alt_is_not_warned_about_because_it_works(rec):
    """Alt goes as WM_SYSKEYDOWN, which menus act on."""

    assert actions.press_keys(make_session({}), "alt+f").warning == ""


def test_a_plain_key_is_not_warned_about(rec):
    for spec in ("enter", "f5", "down", "tab"):
        assert actions.press_keys(make_session({}), spec).warning == "", spec


def test_the_warning_survives_into_the_dictionary_form(rec):
    assert "ctrl" in actions.press_keys(make_session({}), "ctrl+p").as_dict()["warning"]


# --------------------------------------------------------------------------
# menu_select
# --------------------------------------------------------------------------


def menu_session(names):
    nodes = {}
    for index, name in enumerate(names, start=1):
        node = NodeInfo(role="menuitem", name=name, patterns=("expandcollapse", "invoke"),
                        rect=Rect(0, index * 20, 80, index * 20 + 20))
        nodes[f"e{index}"] = (node, FakeElement(node, {
            "expandcollapse": FakePattern(CurrentExpandCollapseState=0),
            "invoke": FakePattern(),
        }))
    session = make_session(nodes)

    def find(query, **kwargs):
        return [(1.0, n) for n, _e in nodes.values() if query in n.name]

    session.find = find
    return session, nodes


def test_single_step_menu_path_does_not_crash(rec):
    """A one-level path never enters the expand branch; the result must still build."""

    session, _nodes = menu_session(["저장"])

    result = actions.menu_select(session, "저장")

    assert result.ok
    assert result.target == "저장"
    assert result.strategy.endswith(":menu")


def test_multi_step_menu_expands_then_invokes(rec):
    session, nodes = menu_session(["파일", "다른 이름으로 저장"])

    result = actions.menu_select(session, "파일 > 다른 이름으로 저장")

    assert result.ok and result.target == "파일 > 다른 이름으로 저장"
    file_expand = nodes["e1"][1].patterns["expandcollapse"]
    assert file_expand.calls == [("Expand",)]          # 상위 메뉴는 펼치고
    assert nodes["e2"][1].patterns["invoke"].calls == [("Invoke",)]  # 말단은 실행


def test_menu_reports_a_missing_step_with_the_path_so_far(rec):
    session, _nodes = menu_session(["파일"])

    with pytest.raises(ActionFailedError, match="없는메뉴"):
        actions.menu_select(session, "파일 > 없는메뉴")


# --------------------------------------------------------------------------
# Engine routing
# --------------------------------------------------------------------------


class Win32ishElement(FakeElement):
    """An element from the window-message backend."""

    engine = "win32"


def test_win32_engine_calls_never_touch_the_com_worker(monkeypatch):
    """The fallback engine exists for machines where COM cannot start.

    Marshalling its window messages onto the UIA worker both boots the COM
    stack it is meant to avoid and makes SendMessage fail with
    RPC_E_CANTCALLOUT_ININPUTSYNCCALL.
    """

    import claude_hands.uia.core as core

    def explode():
        raise AssertionError("win32 engine must not use the COM worker")

    monkeypatch.setattr(core, "get_worker", explode)

    node = button()
    invoke = FakePattern()
    element = Win32ishElement(node, {"invoke": invoke})
    session = make_session({"e1": (node, element)})

    result = actions.click(session, "e1")

    assert result.strategy == "win32:invoke"
    assert invoke.calls == [("Invoke",)]


def test_uia_engine_calls_go_through_the_com_worker(monkeypatch):
    import claude_hands.uia.core as core

    used = []

    class Worker:
        def call(self, func, *a, **k):
            used.append(func)
            return func(*a, **k)

    monkeypatch.setattr(core, "get_worker", lambda: Worker())

    node = button()
    invoke = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    result = actions.click(session, "e1")

    assert result.strategy == "uia:invoke"
    assert used, "UIA calls must be marshalled to the COM worker"


def test_strategy_names_report_the_engine_that_actually_ran(monkeypatch):
    monkeypatch.setattr(actions, "_call", lambda element, func, *a, _timeout=None, **k: func(*a, **k))

    node = NodeInfo(role="checkbox", name="옵션", patterns=("toggle",), toggle_state="off")
    element = Win32ishElement(node, {"toggle": FakePattern(CurrentToggleState=0)})
    session = make_session({"e1": (node, element)})

    assert actions.click(session, "e1").strategy == "win32:toggle"


# --------------------------------------------------------------------------
# Classic Win32 buttons seen through UIA
# --------------------------------------------------------------------------


@pytest.fixture
def buttons(monkeypatch):
    """Stand-ins for the button messages, recording what was sent."""

    sent: list[tuple[str, int]] = []
    states: dict[int, int] = {}

    def press(hwnd):
        sent.append(("BM_CLICK", hwnd))
        states[hwnd] = 0 if states.get(hwnd) else 1

    monkeypatch.setattr(actions, "is_button_class", lambda hwnd: True)
    monkeypatch.setattr(actions, "press_button", press)
    monkeypatch.setattr(actions, "toggle_button", press)
    monkeypatch.setattr(actions, "button_check_state", lambda hwnd: states.get(hwnd, 0))
    return sent


def test_a_win32_push_button_is_pressed_by_message_not_uia_invoke(rec, buttons):
    # UIA's Invoke on these activates their window — measured on a message
    # box's 확인, which took the foreground from the user's Acrobat.
    node = button("확인", hwnd=4242, class_name="Button")
    invoke = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    result = actions.click(session, "e1")

    assert result.strategy == "message:BN_CLICKED"
    assert buttons == [("BM_CLICK", 4242)]
    assert invoke.calls == []


def test_a_win32_checkbox_is_toggled_by_message_and_reads_back(rec, buttons):
    node = NodeInfo(role="checkbox", name="알림 받기", class_name="Button", hwnd=77,
                    patterns=("toggle",), toggle_state="off")
    toggle = FakePattern(CurrentToggleState=0)
    session = make_session({"e1": (node, FakeElement(node, {"toggle": toggle}))})

    result = actions.toggle(session, "e1", to=True)

    assert result.strategy == "message:BN_CLICKED"
    assert "on" in result.detail
    assert toggle.calls == []

    again = actions.toggle(session, "e1", to=True)
    assert again.strategy == "noop"
    assert buttons == [("BM_CLICK", 77)]


def test_buttons_that_are_not_win32_buttons_still_use_uia(rec, buttons):
    # A WPF or UWP button has no HWND of its own.
    node = button("저장", hwnd=0, class_name="Button")
    invoke = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    assert actions.click(session, "e1").strategy == "uia:invoke"
    assert buttons == []


# --------------------------------------------------------------------------
# Buttons only the user presses
# --------------------------------------------------------------------------


def link(name, dom_id="", role="hyperlink"):
    return NodeInfo(role=role, name=name, automation_id=dom_id, patterns=("invoke",),
                    rect=Rect(100, 200, 180, 228))


@pytest.mark.parametrize(
    "node",
    [link("결재올림", "sanctn"), link("결재 올림"), link("결재올림(F2)"), link("[발송]"),
     link("발송"), link("발송의뢰"), link("", "sanctn"), link("결재상신", role="button")],
    ids=lambda n: n.name or n.automation_id,
)
def test_approval_and_sending_buttons_are_never_pressed(rec, node, monkeypatch):
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": pattern}))})

    with pytest.raises(actions.UserOnlyActionError, match="사용자가 직접"):
        actions.click(session, "e1")

    assert pattern.calls == [] and rec.clicks == []


@pytest.mark.parametrize("name", ["결재", "결재하기", "승인", "전결", "대결", "연속결재",
                                  "일괄결재", "일괄과제결재", "결재 (F2)", "문서처리"])
def test_approving_someone_elses_document_is_left_to_the_user(rec, name, monkeypatch):
    # "결재(승인) 버튼도 내가 직접 누를게" — the user, 2026-10-27.
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = link(name, role="button")
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": pattern}))})

    with pytest.raises(actions.UserOnlyActionError):
        actions.click(session, "e1")
    assert pattern.calls == []


@pytest.mark.parametrize("name, dom_id", [("", "processdoc"), ("", "requestModifyLine"),
                                          ("", "ofldcNtt"), ("", "ofldcNttspan"),
                                          ("재지정요청", ""), ("공문게시지정", "")])
def test_the_approval_windows_outward_links_are_refused_by_name_or_id(rec, name, dom_id, monkeypatch):
    # K-에듀파인's 결재 window has no button called 결재: 문서처리 (processdoc)
    # opens the approval dialog, and can submit after a single confirm. The
    # user kept 재지정요청 and 공문게시지정 as well.
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = link(name, dom_id)
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": pattern}))})

    with pytest.raises(actions.UserOnlyActionError):
        actions.click(session, "e1")
    assert pattern.calls == []


@pytest.mark.parametrize("name, dom_id", [("의견조회", "retrieveopinion"), ("이력보기", "histex"),
                                          ("본문복사", "copyBody"), ("요약", "sumry"),
                                          ("개인정보필터", "privFilter")])
def test_the_approval_windows_reading_links_stay_pressable(rec, name, dom_id, monkeypatch):
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = link(name, dom_id)
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": pattern}))})

    assert actions.click(session, "e1").ok


@pytest.mark.parametrize("name, dom_id", [("결재경로", "reportcours"), ("결재경로지정", "btnApprProperty"),
                                          ("결재정보", ""), ("나의결재선", "streReportCours"),
                                          ("결재선 목록", ""), ("반려", "")])
def test_drafting_items_that_only_mention_approval_stay_pressable(rec, name, dom_id, monkeypatch):
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = link(name, dom_id)
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": pattern}))})

    assert actions.click(session, "e1").ok and pattern.calls == [("Invoke",)]


@pytest.mark.parametrize("role, patterns", [("listitem", ("selectionitem",)),
                                            ("radiobutton", ("toggle",))])
def test_choosing_the_kind_of_approval_while_drafting_is_not_approving(rec, role, patterns, monkeypatch):
    # The approver dialog's 결재유형 list offers 결재·전결·대결 as options.
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = NodeInfo(role=role, name="전결", patterns=patterns, rect=Rect(100, 200, 180, 228))
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {p: pattern for p in patterns}))})

    assert actions.click(session, "e1").ok and pattern.calls


def test_the_caption_next_to_the_link_is_refused_too(rec, monkeypatch):
    # The page lists 결재올림 a second time as plain text, and a click on that
    # text falls through to a coordinate click, onto the link underneath.
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    text = NodeInfo(role="text", name="결재올림", rect=Rect(100, 200, 180, 228))
    session = make_session({"e1": (text, FakeElement(text))})

    with pytest.raises(actions.UserOnlyActionError):
        actions.click(session, "e1")
    assert rec.clicks == []


def test_a_table_cell_reading_approval_is_not_a_button(rec, monkeypatch):
    # The 결재경로 table's 처리방법 column says 결재 in a plain cell. The page
    # reports it sits in nothing pressable, so it is not refused — unlike the
    # caption of the 결재올림 link, which does.
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    cell = NodeInfo(role="text", name="결재", rect=Rect(100, 200, 180, 228))
    element = FakeElement(cell)
    element.inside_pressable = False
    caption = NodeInfo(role="text", name="결재", rect=Rect(100, 300, 180, 328))
    session = make_session({"e1": (cell, element), "e2": (caption, FakeElement(caption))})

    assert actions.click(session, "e1").ok
    with pytest.raises(actions.UserOnlyActionError):
        actions.click(session, "e2")


@pytest.mark.parametrize("name, dom_id", [("임시저장", "savetmpr"), ("결재경로", "reportcours"),
                                          ("발송정보", ""), ("자동저장문서", "autosave")])
def test_saving_a_draft_and_its_neighbours_are_pressed_as_usual(rec, name, dom_id, monkeypatch):
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = link(name, dom_id)
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": pattern}))})

    result = actions.click(session, "e1")

    assert result.ok and pattern.calls == [("Invoke",)]


def test_enter_aimed_at_the_send_button_is_refused(rec, monkeypatch):
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = link("결재올림", "sanctn")
    session = make_session({"e1": (node, FakeElement(node))})

    with pytest.raises(actions.UserOnlyActionError):
        actions.press_keys(session, "enter", ref="e1")
    assert rec.keys == []


def test_focusing_the_send_button_is_refused(rec, monkeypatch):
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = link("발송")
    element = FakeElement(node)
    session = make_session({"e1": (node, element)})

    with pytest.raises(actions.UserOnlyActionError):
        actions.focus(session, "e1")
    assert element.focus_calls == 0


def test_a_menu_path_ending_in_send_is_refused_before_anything_opens(rec, monkeypatch):
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    session = make_session({})

    with pytest.raises(actions.UserOnlyActionError):
        actions.menu_select(session, "파일 > 발송")


def test_only_whoever_starts_the_server_can_lift_it(rec, monkeypatch):
    monkeypatch.setenv(actions.ALLOW_SEND_ENV, "1")
    node = link("결재올림", "sanctn")
    pattern = FakePattern()
    session = make_session({"e1": (node, FakeElement(node, {"invoke": pattern}))})

    assert actions.click(session, "e1").ok and pattern.calls == [("Invoke",)]


# --------------------------------------------------------------------------
# call_control
# --------------------------------------------------------------------------


class FakeControl:
    """The page side of a control call: records it and answers as told."""

    def __init__(self, control, answers=None, effects=None):
        self.control = control
        self.calls: list[tuple] = []
        self.answers = answers or {}
        self.effects = effects or {}

    def Call(self, name, spec, args, timeout=30.0):
        self.calls.append((name, tuple(args)))
        if name in self.effects:
            self.effects[name](args)
        return self.answers.get(name)


class FakeWebElement(FakeElement):
    engine = "mshtml"


def control_session(*controls):
    nodes = {}
    for index, pattern in enumerate(controls, start=1):
        node = NodeInfo(role="custom", name=f"control{index}", patterns=("control",))
        nodes[f"e{index}"] = (node, FakeWebElement(node, {"control": pattern}))
    return make_session(nodes)


def hwp(**kw):
    from claude_hands.mshtml.activex import HWP_CONTROL

    return FakeControl(HWP_CONTROL, **kw)


def attachments(**kw):
    from claude_hands.mshtml.activex import HSATTACH_CONTROL

    return FakeControl(HSATTACH_CONTROL, **kw)


def test_a_read_returns_the_controls_answer(rec):
    control = hwp(answers={"GetTextFile": "본문"})
    session = control_session(control)

    result = actions.call_control(session, "e1", "GetTextFile", ["UNICODE", ""])

    assert result.ok and result.value == "본문"
    assert result.strategy == "mshtml:control.GetTextFile"
    assert control.calls == [("GetTextFile", ("UNICODE", ""))]


def test_a_save_is_confirmed_by_the_file_it_left(rec, tmp_path):
    target = tmp_path / "기안.hwp"
    control = hwp(answers={"SaveAs": True},
                  effects={"SaveAs": lambda args: target.write_bytes(b"x" * 10)})

    result = actions.call_control(control_session(control), "e1", "SaveAs", [str(target), "HWP", ""])

    assert result.ok and "10바이트" in result.detail


def test_a_save_that_left_no_file_is_a_failure(rec, tmp_path):
    control = hwp(answers={"SaveAs": True})

    result = actions.call_control(
        control_session(control), "e1", "SaveAs", [str(tmp_path / "기안.hwp"), "HWP", ""]
    )

    assert not result.ok and "생기지 않았습니다" in result.detail


def test_an_existing_file_is_not_saved_over_unless_asked(rec, tmp_path):
    target = tmp_path / "기안.hwp"
    target.write_bytes(b"old")
    control = hwp(answers={"SaveAs": True}, effects={"SaveAs": lambda args: target.write_bytes(b"new")})
    session = control_session(control)

    with pytest.raises(Exception, match="overwrite=True"):
        actions.call_control(session, "e1", "SaveAs", [str(target), "HWP", ""])
    assert control.calls == [] and target.read_bytes() == b"old"

    assert actions.call_control(session, "e1", "SaveAs", [str(target), "HWP", ""], overwrite=True).ok


def test_field_text_is_read_back_after_it_is_put(rec):
    control = hwp(answers={"GetFieldText": "새 제목\r\n"})

    result = actions.call_control(control_session(control), "e1", "PutFieldText", ["제목", "새 제목"])

    assert result.ok
    assert control.calls == [("PutFieldText", ("제목", "새 제목")), ("GetFieldText", ("제목",))]


def test_field_text_that_did_not_take_is_a_failure(rec):
    # A 누름틀 name that does not exist takes the text without complaint.
    control = hwp(answers={"GetFieldText": ""})

    result = actions.call_control(control_session(control), "e1", "PutFieldText", ["졔목", "새 제목"])

    assert not result.ok and "GetFieldList" in result.detail


def test_a_control_saying_false_to_a_change_is_a_failure(rec):
    control = hwp(answers={"MoveToField": False})

    assert not actions.call_control(control_session(control), "e1", "MoveToField", ["없는칸"]).ok


def test_a_read_only_server_reads_but_does_not_save(rec, tmp_path):
    control = hwp(answers={"PageCount": 2})
    session = control_session(control)

    assert actions.call_control(session, "e1", "PageCount", read_only=True).value == 2
    with pytest.raises(ActionFailedError, match="읽기 전용"):
        actions.call_control(session, "e1", "SaveAs", [str(tmp_path / "a.hwp")], read_only=True)
    assert control.calls == [("PageCount", ())]


@pytest.mark.parametrize("method, chosen", [("AddFile", 2), ("GetTextFile", 1)])
def test_without_a_ref_the_control_that_has_the_method_is_used(rec, tmp_path, method, chosen):
    present = tmp_path / "붙임.pdf"
    present.write_bytes(b"%PDF")
    controls = [hwp(), attachments()]
    args = [str(present)] if method == "AddFile" else ["TEXT", ""]

    actions.call_control(control_session(*controls), None, method, args)

    assert [len(c.calls) for c in controls] == [int(chosen == 1), int(chosen == 2)]


def test_a_ref_that_is_not_a_control_is_refused(rec):
    node = button()
    session = make_session({"e1": (node, FakeWebElement(node, {"invoke": FakePattern()}))})

    with pytest.raises(ActionFailedError, match="컨트롤이 아닙니다"):
        actions.call_control(session, "e1", "GetTextFile")


# --------------------------------------------------------------------------
# Found in review: chains that should have stopped
# --------------------------------------------------------------------------


def test_check_on_a_push_button_named_balsong_is_refused(rec, buttons):
    # set_element_state(action="check") reached BM_CLICK three times on 발송.
    node = button("발송", hwnd=4242, class_name="Button")
    session = make_session({"e1": (node, FakeElement(node, {"invoke": FakePattern()}))})

    with pytest.raises(actions.UserOnlyActionError):
        actions.toggle(session, "e1", to=True)
    assert buttons == []


def test_a_selected_radio_button_is_not_pressed_to_turn_it_off(rec, buttons):
    node = NodeInfo(role="radiobutton", name="PDF", class_name="Button", hwnd=78,
                    patterns=("toggle",), toggle_state="on")
    session = make_session({"e1": (node, FakeElement(node, {"toggle": FakePattern()}))})
    actions.toggle(session, "e1", to=True)  # selects it
    pressed = list(buttons)

    with pytest.raises(ActionFailedError, match="라디오"):
        actions.toggle(session, "e1", to=False)
    assert buttons == pressed


def test_a_toggle_that_never_reaches_the_state_asked_for_is_a_failure(rec):
    node = NodeInfo(role="checkbox", name="동의", patterns=("toggle",), toggle_state="off")
    stuck = FakePattern(CurrentToggleState=0)
    stuck.Toggle = lambda: stuck.calls.append(("Toggle",))  # the program refuses
    session = make_session({"e1": (node, FakeElement(node, {"toggle": stuck}))})

    with pytest.raises(ActionFailedError, match="원하는 상태"):
        actions.toggle(session, "e1", to=True)


def test_a_stale_ref_stops_the_click_instead_of_clicking_the_old_spot(rec):
    from claude_hands.session import RefNotFoundError

    node = button("확인")
    invoke = FakePattern()

    def gone():
        raise RefNotFoundError("페이지가 바뀌었습니다")

    invoke.Invoke = gone
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke}))})

    with pytest.raises(RefNotFoundError):
        actions.click(session, "e1")
    assert rec.clicks == []


def test_a_timed_out_click_is_not_tried_a_second_way(rec):
    from claude_hands.uia.core import WorkerTimeoutError

    node = button("저장")
    invoke, legacy = FakePattern(), FakePattern()

    def slow():
        raise WorkerTimeoutError("늦음")

    invoke.Invoke = slow
    session = make_session({"e1": (node, FakeElement(node, {"invoke": invoke, "legacy": legacy}))})

    with pytest.raises(WorkerTimeoutError):
        actions.click(session, "e1")
    assert legacy.calls == [] and rec.clicks == []


def test_a_web_element_the_page_refused_is_not_clicked_by_coordinates(rec):
    class WebLike(FakeElement):
        engine = "mshtml"

    node = button("확인")
    invoke = FakePattern()
    invoke.fail_on = {"Invoke"}
    session = make_session({"e1": (node, WebLike(node, {"invoke": invoke}))})

    with pytest.raises(ActionFailedError, match="snapshot"):
        actions.click(session, "e1")
    assert rec.clicks == []


def test_a_menu_step_needs_a_near_exact_name(rec, monkeypatch):
    node = NodeInfo(role="button", name="임시저장", patterns=("invoke",))
    session = make_session({"e1": (node, FakeElement(node, {"invoke": FakePattern()}))})
    monkeypatch.setattr(session, "find", lambda step, limit=8: [(0.6, node)])
    import claude_hands.win32.menus as menus

    monkeypatch.setattr(menus, "read_menu", lambda hwnd: [])

    with pytest.raises(ActionFailedError, match="찾지 못했습니다"):
        actions.menu_select(session, "저장")


def test_a_toggle_button_named_balsong_is_refused_before_its_toggle_pattern(rec):
    # A UIA toggle button has its own Toggle; the refusal must come first.
    node = NodeInfo(role="button", name="발송", patterns=("toggle",), toggle_state="off")
    toggle = FakePattern(CurrentToggleState=0)
    session = make_session({"e1": (node, FakeElement(node, {"toggle": toggle}))})

    with pytest.raises(actions.UserOnlyActionError):
        actions.toggle(session, "e1", to=True)
    assert toggle.calls == []


# --------------------------------------------------------------------------
# Classic Win32 edit boxes seen through UIA
# --------------------------------------------------------------------------


@pytest.fixture
def edit_box(monkeypatch, rec):
    import claude_hands.win32.defs as defs

    texts = {77: "옛 글"}
    style = {"value": 0}

    class User32:
        def GetWindowLongW(self, hwnd, index):
            return style["value"]

    monkeypatch.setattr(defs, "user32", User32(), raising=False)
    monkeypatch.setattr(actions, "control_text", lambda hwnd: texts[hwnd])

    def set_text(hwnd, text, **kw):
        rec.set_texts.append((hwnd, text))
        texts[hwnd] = text
        return True

    monkeypatch.setattr(actions, "set_window_text", set_text)
    return texts, style


def test_a_win32_edit_is_typed_into_by_message_not_uia_setvalue(rec, edit_box):
    # UIA's SetValue on target_app's 입력란 took the foreground from the user.
    node = NodeInfo(role="edit", name="입력란", class_name="Edit", hwnd=77, patterns=("value",))
    value = FakePattern(CurrentValue="옛 글")
    session = make_session({"e1": (node, FakeElement(node, {"value": value}))})

    result = actions.type_text(session, "e1", "새 글")

    assert result.strategy == "message:WM_SETTEXT"
    assert rec.set_texts == [(77, "새 글")]
    assert value.calls == []


def test_appending_to_a_win32_edit_reads_what_is_there_now(rec, edit_box):
    texts, _style = edit_box
    node = NodeInfo(role="edit", name="입력란", class_name="Edit", hwnd=77, value="스냅샷 값")
    session = make_session({"e1": (node, FakeElement(node, {}))})

    actions.type_text(session, "e1", "+", clear=False)

    assert texts[77] == "옛 글+"


def test_a_read_only_win32_edit_is_left_alone(rec, edit_box):
    _texts, style = edit_box
    style["value"] = actions.ES_READONLY
    node = NodeInfo(role="edit", name="합계", class_name="Edit", hwnd=77)
    session = make_session({"e1": (node, FakeElement(node, {}))})

    with pytest.raises(actions.ReadOnlyFieldError):
        actions.type_text(session, "e1", "0")
    assert rec.set_texts == []


# --------------------------------------------------------------------------
# Classic Win32 lists, combos and trees seen through UIA
# --------------------------------------------------------------------------


class FakeLists:
    """Stand-ins for win32/lists.py, recording what each control was sent."""

    def __init__(self):
        self.kinds: dict[int, str] = {}
        self.texts: dict[int, list[str]] = {}
        self.editable: set[int] = set()
        self.dropped: set[int] = set()
        self.edit_text: dict[int, str] = {}
        self.sent: list[tuple] = []


@pytest.fixture
def lists(monkeypatch):
    fake = FakeLists()

    def record(name):
        return lambda *a, **k: fake.sent.append((name,) + a + tuple(sorted(k.items())))

    def set_edit(hwnd, text):
        fake.sent.append(("combo_set_edit_text", hwnd, text))
        fake.edit_text[hwnd] = text

    def show(hwnd, on):
        fake.sent.append(("combo_show_dropdown", hwnd, on))
        (fake.dropped.add if on else fake.dropped.discard)(hwnd)

    def expand_tree(hwnd, item, *, collapse=False):
        fake.sent.append(("tree_expand", hwnd, item, collapse))
        return "접음" if collapse else "펼침"

    monkeypatch.setattr(actions, "list_kind", lambda hwnd: fake.kinds.get(hwnd, ""))
    for name in ("listbox_texts", "listview_texts", "combo_texts"):
        monkeypatch.setattr(actions, name, lambda hwnd: fake.texts[hwnd])
    for name in ("listbox_select", "listview_select", "combo_select", "tree_select"):
        monkeypatch.setattr(actions, name, record(name))
    monkeypatch.setattr(actions, "tree_find", lambda hwnd, path: ("item", hwnd, tuple(path)))
    monkeypatch.setattr(actions, "tree_expand", expand_tree)
    monkeypatch.setattr(actions, "combo_editable", lambda hwnd: hwnd in fake.editable)
    monkeypatch.setattr(actions, "combo_dropped", lambda hwnd: hwnd in fake.dropped)
    monkeypatch.setattr(actions, "combo_show_dropdown", show)
    monkeypatch.setattr(actions, "combo_set_edit_text", set_edit)
    monkeypatch.setattr(actions, "control_text", lambda hwnd: fake.edit_text.get(hwnd, ""))
    monkeypatch.setattr(actions, "combo_for_dropdown", lambda lst, top: 600 if lst == 650 else 0)
    return fake


def nested_session(control: NodeInfo, refs: dict[str, tuple[NodeInfo, FakeElement]]) -> WindowSession:
    """A session whose tree is window → control → (items as already nested)."""

    session = make_session({"c": (control, FakeElement(control))})
    for ref, (node, element) in refs.items():
        node.ref = ref
        session.refs[ref] = node
        session.elements[id(node)] = element
    return session


def items_of(control: NodeInfo, names, role="listitem", **kw):
    nodes = [NodeInfo(role=role, name=name, patterns=("selectionitem",), **kw) for name in names]
    control.children.extend(nodes)
    return nodes


def test_a_listbox_item_is_chosen_by_message_not_uia_select(rec, lists):
    # UIA's Select on a ListBox item handed the foreground to its process, even
    # with the window minimised (measured).
    box = NodeInfo(role="list", name="과일", class_name="ListBox", hwnd=500)
    lists.kinds[500], lists.texts[500] = "listbox", ["사과", "배", "포도"]
    _apple, pear, _grape = items_of(box, ["사과", "배", "포도"])
    select = FakePattern()
    legacy = FakePattern(CurrentChildId=2)  # MSAA counts from 1
    session = nested_session(
        box, {"e1": (pear, FakeElement(pear, {"selectionitem": select, "legacy": legacy}))}
    )

    result = actions.click(session, "e1")

    assert result.strategy == "message:LB_SETCURSEL"
    assert lists.sent == [("listbox_select", 500, 1, ("add", False))]
    assert select.calls == [] and rec.clicks == []


def test_adding_to_a_listbox_selection_keeps_the_rest(rec, lists):
    box = NodeInfo(role="list", name="과일", class_name="ListBox", hwnd=500)
    lists.kinds[500], lists.texts[500] = "listbox", ["사과", "배"]
    _apple, pear = items_of(box, ["사과", "배"])
    session = nested_session(box, {"e1": (pear, FakeElement(pear))})

    result = actions.select(session, "e1", add=True)

    assert result.strategy == "message:LB_SETSEL"
    assert lists.sent == [("listbox_select", 500, 1, ("add", True))]


def test_a_listview_row_is_found_by_its_automation_id(rec, lists):
    view = NodeInfo(role="list", name="명단", class_name="SysListView32", hwnd=510)
    lists.kinds[510], lists.texts[510] = "listview", ["가람", "나래", "가람"]
    row = NodeInfo(role="listitem", name="가람", automation_id="ListViewItem-2")
    view.children.append(row)
    session = nested_session(view, {"e1": (row, FakeElement(row))})

    result = actions.select(session, "e1")

    # The two 가람 rows are told apart by where UIA says this one is.
    assert result.strategy == "message:LVM_SETITEMSTATE"
    assert lists.sent == [("listview_select", 510, 2, ("add", False))]


def test_a_tree_item_is_found_by_its_path_and_twin_index(rec, lists):
    tree = NodeInfo(role="tree", name="분류", class_name="SysTreeView32", hwnd=520)
    lists.kinds[520] = "treeview"
    _fruit_a, fruit_b = items_of(tree, ["과일", "과일"], role="treeitem")
    (persimmon,) = items_of(fruit_b, ["감"], role="treeitem")
    session = nested_session(tree, {"e1": (persimmon, FakeElement(persimmon)),
                                    "e2": (fruit_b, FakeElement(fruit_b))})

    assert actions.select(session, "e1").strategy == "message:TVM_SELECTITEM"
    assert lists.sent == [("tree_select", 520, ("item", 520, (("과일", 1), ("감", 0))))]

    lists.sent.clear()
    result = actions.expand(session, "e2", collapse=True)
    assert result.strategy == "message:TVM_EXPAND" and result.detail == "접음"
    assert lists.sent == [("tree_expand", 520, ("item", 520, (("과일", 1),)), True)]


def test_a_combo_opens_by_message_and_a_click_toggles_it(rec, lists):
    combo = NodeInfo(role="combobox", name="학년", class_name="ComboBox", hwnd=600,
                     patterns=("expandcollapse",))
    lists.kinds[600] = "combobox"
    expand = FakePattern()
    session = make_session({"e1": (combo, FakeElement(combo, {"expandcollapse": expand}))})

    assert actions.expand(session, "e1").strategy == "message:CB_SHOWDROPDOWN"
    assert actions.click(session, "e1").detail == "목록 닫힘"
    assert lists.sent == [("combo_show_dropdown", 600, True), ("combo_show_dropdown", 600, False)]
    assert expand.calls == []


def test_an_item_in_an_open_combos_list_is_chosen_in_the_combo(rec, lists):
    # The dropped-down list is a separate ComboLBox window; choosing there must
    # go to the combo so it notifies its parent.
    drop = NodeInfo(role="list", name="", class_name="ComboLBox", hwnd=650)
    lists.kinds[650], lists.texts[600] = "combolbox", ["하나", "둘", "셋"]
    (three,) = items_of(drop, ["셋"])
    session = nested_session(drop, {"e1": (three, FakeElement(three))})

    assert actions.click(session, "e1").strategy == "message:CB_SETCURSEL"
    assert lists.sent == [("combo_select", 600, 2)]


def test_typing_into_a_combo_chooses_the_matching_item(rec, lists):
    combo = NodeInfo(role="combobox", name="학년", class_name="ComboBox", hwnd=600)
    lists.kinds[600], lists.texts[600] = "combobox", ["1학년", "2학년"]
    value = FakePattern(CurrentValue="")
    session = make_session({"e1": (combo, FakeElement(combo, {"value": value}))})

    result = actions.type_text(session, "e1", "2학년")

    assert result.strategy == "message:CB_SETCURSEL"
    assert lists.sent == [("combo_select", 600, 1)]
    assert value.calls == []


def test_an_editable_combo_takes_text_that_is_not_an_item(rec, lists):
    combo = NodeInfo(role="combobox", name="검색어", class_name="ComboBox", hwnd=600)
    lists.kinds[600], lists.texts[600] = "combobox", ["최근1"]
    lists.editable.add(600)
    session = make_session({"e1": (combo, FakeElement(combo))})

    result = actions.type_text(session, "e1", "새 낱말")

    assert result.strategy == "message:WM_SETTEXT"
    assert lists.sent == [("combo_set_edit_text", 600, "새 낱말")]


def test_a_pick_only_combo_names_what_it_offers_instead_of_guessing(rec, lists):
    combo = NodeInfo(role="combobox", name="학년", class_name="ComboBox", hwnd=600)
    lists.kinds[600], lists.texts[600] = "combobox", ["1학년", "2학년"]
    session = make_session({"e1": (combo, FakeElement(combo))})

    with pytest.raises(ActionFailedError, match="「1학년」, 「2학년」"):
        actions.type_text(session, "e1", "3학년")
    assert lists.sent == []


def test_lists_without_a_window_of_their_own_still_use_uia(rec, lists):
    # WPF and UWP lists have no HWND; their UIA patterns do not steal focus.
    box = NodeInfo(role="list", name="과일", class_name="ListBox", hwnd=0)
    (pear,) = items_of(box, ["배"])
    select = FakePattern()
    session = nested_session(box, {"e1": (pear, FakeElement(pear, {"selectionitem": select}))})

    assert actions.select(session, "e1").strategy == "uia:selectionitem"
    assert select.calls == [("Select",)] and lists.sent == []


# --------------------------------------------------------------------------
# Found live (2026-11-05): 자동발송 is the user's, though it is a checkbox
# --------------------------------------------------------------------------


@pytest.mark.parametrize("dom_id", ["autoSendGian", "autoSendGianView"])
def test_the_auto_send_checkbox_is_left_to_the_user(rec, dom_id, monkeypatch):
    # 체크해 두면 결재가 끝나는 순간 문서가 나갑니다. 체크칸이라 CHOOSING_ROLES 로
    # 빠져나가던 것을, id 로 먼저 막습니다.
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = NodeInfo(role="checkbox", name="자동발송", automation_id=dom_id,
                    patterns=("toggle",), toggle_state="off")
    toggle = FakePattern(CurrentToggleState=0)
    session = make_session({"e1": (node, FakeElement(node, {"toggle": toggle}))})

    with pytest.raises(actions.UserOnlyActionError):
        actions.toggle(session, "e1", to=True)
    with pytest.raises(actions.UserOnlyActionError):
        actions.click(session, "e1")
    assert toggle.calls == []


def test_other_checkboxes_named_like_approval_stay_choosable(rec, monkeypatch):
    monkeypatch.delenv(actions.ALLOW_SEND_ENV, raising=False)
    node = NodeInfo(role="checkbox", name="결재", automation_id="chkLine1",
                    patterns=("toggle",), toggle_state="off")
    toggle = FakePattern(CurrentToggleState=0)
    session = make_session({"e1": (node, FakeElement(node, {"toggle": toggle}))})

    assert actions.toggle(session, "e1", to=True).ok


def test_multi_line_field_text_reads_back_as_written(rec):
    # 실측 실패: \n 으로 넣고 \n 없이 되읽혀 「되읽은 값이 다릅니다」.
    control = hwp(answers={"GetFieldText": "1. 관련\r\n2. 내용"})

    result = actions.call_control(control_session(control), "e1", "PutFieldText",
                                  ["본문", "1. 관련\n2. 내용"])

    assert result.ok
    assert control.calls[0] == ("PutFieldText", ("본문", "1. 관련\r\n2. 내용"))


def test_a_table_is_confirmed_by_reading_the_body_back(rec):
    bodies = iter(["머리 문단\r\n", "머리 문단\r\n번호\r\n성명\r\n1\r\n홍길동\r\n"])
    control = hwp(answers={"InsertTable": True})
    control.answers = {"InsertTable": True}
    original = control.Call

    def call(name, spec, args, timeout=30.0):
        if name == "GetTextFile":
            control.calls.append((name, tuple(args)))
            return next(bodies)
        return original(name, spec, args, timeout)

    control.Call = call
    result = actions.call_control(control_session(control), "e1", "InsertTable",
                                  [None, None, "번호\t성명\n1\t홍길동"])

    assert result.ok and "되읽어 확인" in result.detail
    assert [c[0] for c in control.calls] == ["GetTextFile", "InsertTable", "GetTextFile"]


def test_a_table_whose_text_did_not_land_is_a_failure(rec):
    control = hwp(answers={"InsertTable": True, "GetTextFile": "머리 문단\r\n"})

    result = actions.call_control(control_session(control), "e1", "InsertTable", [None, None, "번호\t성명"])

    assert not result.ok and "번호" in result.detail


def format_items(bodies, answer="done|3|2|"):
    control = hwp(answers={"FormatItems": answer})
    original, texts = control.Call, iter(bodies)

    def call(name, spec, args, timeout=30.0):
        if name == "GetTextFile":
            control.calls.append((name, tuple(args)))
            return next(texts)
        return original(name, spec, args, timeout)

    control.Call = call
    return control, actions.call_control(control_session(control), "e1", "FormatItems", ["본문"])


def test_item_format_is_confirmed_by_the_text_staying_the_same(rec):
    control, result = format_items(["1. 가\r\n", "1. 가\r\n"])

    assert result.ok and "번호 항목 2개" in result.detail and "그대로" in result.detail
    assert [c[0] for c in control.calls] == ["GetTextFile", "FormatItems", "GetTextFile"]


@pytest.mark.parametrize("bodies", [("1. 가\r\n", "1. \r\n"), ("", "")])
def test_item_format_that_cannot_show_the_text_unchanged_is_a_failure(rec, bodies):
    _, result = format_items(bodies)

    assert not result.ok and "Undo" in result.detail


def test_item_format_says_which_paragraph_did_not_take(rec):
    _, result = format_items(["1. 가\r\n", "1. 가\r\n"], answer="done|3|2|2")

    assert not result.ok and "2번째" in result.detail
