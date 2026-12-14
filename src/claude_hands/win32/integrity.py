"""Whether Windows lets this process act on another process's windows.

A program that runs as administrator (High integrity) is shielded from a
normal-rights process (Medium) by User Interface Privilege Isolation (UIPI):
UI Automation cannot see into it, and almost every window message sent to it
is dropped. Measured 2026-12-14 on 스쿨마스터 2027, whose ``schoolmaster.exe``
manifest says ``requireAdministrator`` so every screen it opens inherits High:

- passed: ``WM_GETTEXT``, ``WM_GETTEXTLENGTH``, ``WM_NULL``
- refused with ERROR_ACCESS_DENIED: ``BM_GETSTATE``, ``WM_SETTEXT``,
  ``WM_NCHITTEST``, ``WM_GETFONT``, ``WM_GETDLGCODE``, and ``PrintWindow``

So text can be read, and nothing can be pressed, typed or drawn. Posting mouse
messages at window coordinates does not get around it; they are refused the
same way. Before this module the tools said a click was delivered when Windows
had thrown it away.
"""

from __future__ import annotations

import ctypes
import functools
from typing import Optional

from .defs import IS_WINDOWS, ClaudeHandsError

# Mandatory integrity level RIDs (winnt.h).
LOW = 0x1000
MEDIUM = 0x2000
HIGH = 0x3000
SYSTEM = 0x4000

_NAMES = {LOW: "낮음", MEDIUM: "일반", HIGH: "관리자", SYSTEM: "시스템"}

PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
TOKEN_QUERY = 0x0008
TOKEN_INTEGRITY_LEVEL = 25


class UipiBlockedError(ClaudeHandsError):
    """Raised before an action that Windows would silently drop."""


def level_name(level: Optional[int]) -> str:
    if level is None:
        return "알 수 없음"
    best = max((rid for rid in _NAMES if rid <= level), default=LOW)
    return _NAMES[best]


def _token_level(token) -> Optional[int]:
    from ctypes import wintypes

    advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
    advapi32.GetTokenInformation.argtypes = [
        wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(wintypes.DWORD)
    ]
    advapi32.GetSidSubAuthorityCount.argtypes = [ctypes.c_void_p]
    advapi32.GetSidSubAuthorityCount.restype = ctypes.POINTER(ctypes.c_ubyte)
    advapi32.GetSidSubAuthority.argtypes = [ctypes.c_void_p, wintypes.DWORD]
    advapi32.GetSidSubAuthority.restype = ctypes.POINTER(wintypes.DWORD)

    size = wintypes.DWORD()
    advapi32.GetTokenInformation(token, TOKEN_INTEGRITY_LEVEL, None, 0, ctypes.byref(size))
    if not size.value:
        return None
    buffer = ctypes.create_string_buffer(size.value)
    if not advapi32.GetTokenInformation(
        token, TOKEN_INTEGRITY_LEVEL, buffer, size, ctypes.byref(size)
    ):
        return None
    # TOKEN_MANDATORY_LABEL starts with SID_AND_ATTRIBUTES, whose first field
    # is the SID pointer.
    sid = ctypes.cast(buffer, ctypes.POINTER(ctypes.c_void_p))[0]
    count = advapi32.GetSidSubAuthorityCount(sid)[0]
    if not count:
        return None
    return int(advapi32.GetSidSubAuthority(sid, count - 1)[0])


def process_integrity(pid: int) -> Optional[int]:
    """The integrity level of process ``pid``, or None when it cannot be read."""

    if not IS_WINDOWS or not pid:
        return None
    from ctypes import wintypes

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
    kernel32.OpenProcess.restype = wintypes.HANDLE
    advapi32.OpenProcessToken.argtypes = [wintypes.HANDLE, wintypes.DWORD, ctypes.POINTER(wintypes.HANDLE)]
    kernel32.CloseHandle.argtypes = [wintypes.HANDLE]

    process = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
    if not process:
        return None
    try:
        token = wintypes.HANDLE()
        if not advapi32.OpenProcessToken(process, TOKEN_QUERY, ctypes.byref(token)):
            return None
        try:
            return _token_level(token)
        finally:
            kernel32.CloseHandle(token)
    finally:
        kernel32.CloseHandle(process)


@functools.lru_cache(maxsize=1)
def own_integrity() -> Optional[int]:
    import os

    return process_integrity(os.getpid())


def blocked(pid: int) -> bool:
    """True when ``pid`` runs above this process, so UIPI stands between us.

    Unknown levels count as not blocked: guessing "blocked" would refuse work
    that might well succeed, and the action's own result still says what
    happened.
    """

    target = process_integrity(pid)
    mine = own_integrity()
    return target is not None and mine is not None and target > mine


def explain(process: str = "") -> str:
    """One paragraph a caller can act on, naming what still works."""

    who = f"{process} " if process else ""
    return (
        f"이 창({who}프로세스)은 관리자 권한으로 떠 있고 claude-hands 는 "
        f"{level_name(own_integrity())} 권한입니다. Windows(UIPI)가 낮은 권한에서 높은 권한 "
        "창으로 가는 조작을 막으므로 글자 읽기(snapshot·read_text·find_elements)만 됩니다. "
        "누르기·입력·키·스크롤·창 그림·UI Automation 은 창에 닿지 않습니다. "
        "조작하려면 claude-hands 를 띄우는 프로그램(Claude 등)을 관리자 권한으로 실행하거나, "
        "그 프로그램을 일반 권한으로 실행해야 합니다."
    )


def require_reachable(pid: int, process: str = "") -> None:
    if blocked(pid):
        raise UipiBlockedError(explain(process))
