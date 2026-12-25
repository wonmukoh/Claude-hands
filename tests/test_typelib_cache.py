"""The UIA wrapper must load whatever comtypes has cached on disk.

0.2.10 was baked on one PC and could not use UI Automation on another: the
cached wrapper carries the DLL's mtime of the PC that made it, and the npm
package's .pyc are never re-checked, so comtypes' rewritten .py was not read.
"""

import py_compile
import subprocess
import sys
from types import SimpleNamespace

import pytest

from claude_hands.uia import core

UIA = "_944DE083_8FB8_45CF_BCB7_C477ACB2F897_0_1_0"
STDOLE = "_00020430_0000_0000_C000_000000000046_0_2_0"
STALE = 'raise ImportError("Typelib different than module")\n'

LOAD = """
import os, sys
days, real = float(sys.argv[3]), os.stat
class Moved:
    def __init__(self, st): self._st = st
    def __getattr__(self, name): return getattr(self._st, name)
    @property
    def st_mtime(self): return self._st.st_mtime + days * 86400
def stat(path, *args, **kwargs):
    st = real(path, *args, **kwargs)
    return Moved(st) if str(path).lower().endswith(("uiautomationcore.dll", ".tlb")) else st
if days:
    os.stat = stat   # what this process sees; the DLL itself is not touched
from claude_hands.uia import core
core.prefer_mta()
import comtypes.gen
comtypes.gen.__path__[:] = [sys.argv[1]]   # not the wrappers this Python already has
import comtypes.client
if sys.argv[2] == "stock":
    core._typelib_module = lambda client, source: client.GetModule(source)
comtypes.client.gen_dir = sys.argv[1]
try:
    module, automation = core._load()
except core.UiaUnavailableError as exc:
    print("refused", "Typelib different than module" in str(exc))
else:
    print("loaded", bool(automation.GetRootElement()), comtypes.client.gen_dir == sys.argv[1])
"""


def start(folder, how, days=0):
    return subprocess.Popen([sys.executable, "-c", LOAD, str(folder), how, str(days)],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)


def said(proc):
    out, err = proc.communicate(timeout=60)
    return out.strip() or err


def freeze(folder):
    """The .pyc as in the npm package: Python never checks them against the .py."""

    for source in folder.glob("*.py"):
        py_compile.compile(str(source), invalidation_mode=py_compile.PycInvalidationMode.UNCHECKED_HASH)


def files(folder):
    return {p: p.read_bytes() for p in folder.rglob("*") if p.is_file()}


def test_the_wrapper_is_never_written_and_the_setting_is_put_back():
    seen = []
    client = SimpleNamespace(gen_dir="cache")
    client.GetModule = lambda source: seen.append((source, client.gen_dir)) or "module"
    assert core._typelib_module(client, "x.dll") == "module"
    assert seen == [("x.dll", None)]
    assert client.gen_dir == "cache"


def test_the_setting_is_put_back_after_a_failure():
    client = SimpleNamespace(gen_dir="cache")

    def fail(source):
        raise OSError("no such library")

    client.GetModule = fail
    with pytest.raises(OSError):
        core._typelib_module(client, "x.dll")
    assert client.gen_dir == "cache"


windows = pytest.mark.skipif(sys.platform != "win32", reason="needs UIAutomationCore.dll")


@windows
@pytest.mark.parametrize("how, expected", [("stock", "refused True"), ("ours", "loaded True True")])
def test_a_cache_baked_on_another_pc_does_not_stop_uia(tmp_path, how, expected):
    for name in (UIA, STDOLE):
        (tmp_path / f"{name}.py").write_text(STALE, encoding="utf-8")
    freeze(tmp_path)
    before = files(tmp_path)
    assert said(start(tmp_path, how)) == expected
    if how == "ours":
        assert files(tmp_path) == before


@windows
def test_a_windows_update_after_first_use_does_not_stop_uia(tmp_path):
    """0.2.9: right on the PC that baked it, until the DLL there is replaced."""

    assert said(start(tmp_path, "stock")) == "loaded True True"   # makes a real cache for this DLL
    assert (tmp_path / f"{UIA}.py").exists()
    freeze(tmp_path)
    assert said(start(tmp_path, "stock")) == "loaded True True"
    before = files(tmp_path)
    assert said(start(tmp_path, "ours", days=30)) == "loaded True True"
    assert said(start(tmp_path, "ours", days=60)) == "loaded True True"
    assert files(tmp_path) == before
    assert said(start(tmp_path, "stock", days=30)) == "refused True"


@windows
def test_servers_starting_together_from_one_folder_all_get_uia(tmp_path):
    procs = [start(tmp_path, "ours", days=i) for i in range(6)]
    assert [said(p) for p in procs] == ["loaded True True"] * 6
    assert files(tmp_path) == {}
