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
import sys
from claude_hands.uia import core
core.prefer_mta()
import comtypes.gen
comtypes.gen.__path__.insert(0, sys.argv[1])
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


@pytest.mark.skipif(sys.platform != "win32", reason="needs UIAutomationCore.dll")
@pytest.mark.parametrize("how, said", [("stock", "refused True"), ("ours", "loaded True True")])
def test_a_cache_baked_on_another_pc_does_not_stop_uia(tmp_path, how, said):
    """As in the npm package: stale wrappers whose .pyc Python does not re-check."""

    for name in (UIA, STDOLE):
        source = tmp_path / f"{name}.py"
        source.write_text(STALE, encoding="utf-8")
        py_compile.compile(str(source), invalidation_mode=py_compile.PycInvalidationMode.UNCHECKED_HASH)
    before = {p: p.read_bytes() for p in tmp_path.rglob("*") if p.is_file()}
    ran = subprocess.run([sys.executable, "-c", LOAD, str(tmp_path), how], capture_output=True, text=True, timeout=60)
    assert ran.stdout.strip() == said, ran.stderr
    if how == "ours":
        assert {p: p.read_bytes() for p in tmp_path.rglob("*") if p.is_file()} == before
