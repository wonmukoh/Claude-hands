"""Check a built bundle the way a teacher's PC would meet it.

    py packaging/smoke.py dist/claude-hands
    py packaging/smoke.py --npm dist/wmxe-claude-hands-<판>.tgz

With ``--npm`` the packed npm package is run the way ``npx -y @wmxe/claude-hands``
runs it — npx installs it into its own cache (here a fresh one in the empty
folder) and starts the launcher — and the same checks follow. No file in the
installed package may be added or changed by running it.

The bundle folder is copied into an empty folder and started there with PATH cut down
to Windows' own folders, every PYTHON* variable removed, and APPDATA /
LOCALAPPDATA / TEMP pointed at that folder — so it cannot lean on an installed
Python, on site-packages, or on a comtypes cache this PC built earlier.

Then, over stdio as Claude would: MCP initialize, the 16 tools listed, and real
work through UI Automation against ``examples/list_target.py`` (started far off
screen): attach, find an item, choose it. The foreground must not move to the
target, and the target must report the selection. Finally ``doctor`` and
a plain script importing claude_hands (as the 기안 skill's fill_draft.py does)
are run with the same bundled python.exe. Nothing may be written to APPDATA or
into the bundle: on a teacher's PC the folder may not be writable.

The PC that bakes is also the PC that runs this, which is how 0.2.10 passed here
and had no UI Automation anywhere else. So the UIA attach is repeated as another
PC would see it: UIAutomationCore.dll reported with a different mtime, twice in a
row with different ones (a Windows update after first use), then several servers
at once from the one folder, then with the folder refusing every write.
"""

from __future__ import annotations

import ctypes
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tomllib
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TOOLS = {
    "list_windows", "attach_window", "detach_window", "snapshot", "find_elements", "read_text",
    "screenshot_window", "click_element", "type_text", "press_keys", "scroll", "set_element_state",
    "call_control_method", "menu_select", "wait_for_element", "control_window",
}
user32 = ctypes.windll.user32
SERVERS = 6   # one per open Claude session, all from the one installed folder

# Runs the server with the type libraries' mtime moved by argv[1] days. Only what
# this process reads is changed; the DLL itself is not touched.
OTHER_PC = """
import os, runpy, sys
real, days = os.stat, float(sys.argv.pop(1))
class Moved:
    def __init__(self, st): self._st = st
    def __getattr__(self, name): return getattr(self._st, name)
    @property
    def st_mtime(self): return self._st.st_mtime + days * 86400
def stat(path, *args, **kwargs):
    st = real(path, *args, **kwargs)
    name = str(path).lower()
    return Moved(st) if name.endswith(("uiautomationcore.dll", ".tlb")) else st
os.stat = stat
runpy.run_module("claude_hands.server", run_name="__main__")
"""
with open(ROOT / "pyproject.toml", "rb") as _f:
    VERSION = tomllib.load(_f)["project"]["version"]


def clean_env(home: Path) -> dict:
    windir = os.environ.get("SystemRoot", r"C:\Windows")
    env = {k: v for k, v in os.environ.items() if not k.upper().startswith(("PYTHON", "VIRTUAL_ENV", "CONDA"))}
    env.update(
        PATH=os.pathsep.join([os.path.join(windir, "System32"), windir,
                              os.path.join(windir, "System32", "WindowsPowerShell", "v1.0")]),
        APPDATA=str(home / "appdata"), LOCALAPPDATA=str(home / "localappdata"),
        TEMP=str(home / "temp"), TMP=str(home / "temp"),
    )
    for key in ("APPDATA", "LOCALAPPDATA", "TEMP"):
        Path(env[key]).mkdir(exist_ok=True)
    return env


class Server:
    def __init__(self, command: list, env: dict, cwd: Path):
        # stderr to a file: the server logs every request there, and a full pipe
        # nobody reads would stall it.
        self.errors = open(cwd / "server-stderr.txt", "wb")
        self.proc = subprocess.Popen(command, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                     stderr=self.errors, env=env, cwd=cwd)
        self.next_id = 0

    def send(self, method, params=None, notify=False):
        message = {"jsonrpc": "2.0", "method": method}
        if params is not None:
            message["params"] = params
        if not notify:
            self.next_id += 1
            message["id"] = self.next_id
        self.proc.stdin.write((json.dumps(message, ensure_ascii=False) + "\n").encode("utf-8"))
        self.proc.stdin.flush()
        if notify:
            return None
        while True:
            line = self.proc.stdout.readline()
            if not line:
                self.errors.flush()
                tail = Path(self.errors.name).read_bytes().decode("utf-8", "replace")[-2000:]
                raise RuntimeError("서버가 끝났습니다: " + tail)
            reply = json.loads(line)
            if reply.get("id") == self.next_id:
                return reply

    def call(self, name, **arguments):
        reply = self.send("tools/call", {"name": name, "arguments": arguments})
        result = reply["result"]
        text = "".join(c.get("text", "") for c in result["content"])
        if result.get("isError"):
            raise RuntimeError(f"{name}: {text}")
        return text

    def close(self):
        self.proc.stdin.close()
        try:
            self.proc.wait(10)
        except subprocess.TimeoutExpired:
            self.proc.kill()
        self.errors.close()


def uia_attach(command: list, env: dict, folder: Path, hwnd: int, ready=None) -> str:
    """Start a server, attach with UI Automation, read one item. '' when it all worked."""

    folder.mkdir()
    server = Server(command, env, folder)
    try:
        server.send("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                                   "clientInfo": {"name": "smoke", "version": "1"}})
        server.send("notifications/initialized", notify=True)
        if ready is not None:
            ready.wait(60)   # every server up, so that the first attaches fall together
        attached = server.call("attach_window", hwnd=hwnd, engine="uia")
        if "uia" not in attached.lower():
            return attached[:200]
        found = server.call("find_elements", query="배", role="listitem")
        return "" if re.search(r"\be\d+\b", found) else "요소 없음: " + found[:200]
    except Exception as exc:  # noqa: BLE001 - reported as a failed check
        return " ".join(str(exc).split())[:300]
    finally:
        server.close()


class Locked:
    """The folder refuses new and changed files while this is open (a deny entry, then taken off)."""

    EVERYONE = "*S-1-1-0"

    def __init__(self, folder: Path):
        self.folder = folder

    def __enter__(self):
        subprocess.run(["icacls", str(self.folder), "/deny", self.EVERYONE + ":(OI)(CI)(WD,AD,WEA,WA)", "/Q"],
                       check=True, capture_output=True)
        return self

    def refuses(self, inside: Path) -> bool:
        try:
            (inside / "probe.txt").write_text("x")
        except PermissionError:
            return True
        return False

    def __exit__(self, *exc):
        subprocess.run(["icacls", str(self.folder), "/remove:d", self.EVERYONE, "/Q"],
                       check=True, capture_output=True)


def npx_command(home: Path, env: dict, tgz: Path) -> list:
    """npx, run by node directly, set to install ``tgz`` into a cache in ``home``."""

    node = shutil.which("node")
    if not node:
        raise SystemExit("--npm 점검에는 node 가 필요합니다.")
    npx_cli = Path(node).parent / "node_modules" / "npm" / "bin" / "npx-cli.js"
    env["PATH"] = str(Path(node).parent) + os.pathsep + env["PATH"]
    env.update(npm_config_cache=str(home / "npm-cache"), npm_config_update_notifier="false",
               npm_config_fund="false", npm_config_audit="false")
    return [node, str(npx_cli), "--yes", "--package", str(tgz), "claude-hands"]


def files_of(folder: Path) -> dict:
    return {str(p.relative_to(folder)): (p.stat().st_size, p.stat().st_mtime_ns)
            for p in folder.rglob("*") if p.is_file()}


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    npm_mode = sys.argv[1] == "--npm"
    source = Path(sys.argv[2 if npm_mode else 1]).resolve()
    results: list[tuple[bool, str]] = []

    def check(label, ok, detail=""):
        results.append((bool(ok), label))
        print(("통과" if ok else "실패"), label, detail)

    with tempfile.TemporaryDirectory(prefix="hands-smoke-") as tmp:
        home = Path(tmp)
        env = clean_env(home)
        if npm_mode:
            launcher = npx_command(home, env, source)
            said = subprocess.run(launcher + ["--version"], capture_output=True, env=env, cwd=home, timeout=600)
            check("npx 로 받기", said.returncode == 0 and said.stdout.decode().strip() == VERSION,
                  said.stdout.decode("utf-8", "replace").strip() or said.stderr.decode("utf-8", "replace")[-300:])
            found = list((home / "npm-cache" / "_npx").glob("*/node_modules/@wmxe/claude-hands"))
            if not found:
                print("npx 캐시에서 꾸러미를 찾지 못했습니다.")
                return 1
            bundle = found[0]
            server_cmd, doctor_cmd, script_cmd = launcher, launcher + ["doctor"], launcher + ["python"]
        else:
            bundle = home / source.name
            shutil.copytree(source, bundle)
            python = str(bundle / "python" / "python.exe")
            server_cmd = [python, "-m", "claude_hands.server"]
            doctor_cmd = [python, "-m", "claude_hands.cli", "doctor"]
            script_cmd = [python]
        before = files_of(bundle)
        # Wrappers carry this PC's DLL mtime: here they load, on any other PC they are refused.
        gen = bundle / "python" / "Lib" / "site-packages" / "comtypes" / "gen"
        baked = sorted(p.name for p in gen.glob("*.py") if p.name != "__init__.py")
        check("굽는 PC 의 comtypes 캐시를 싣지 않음", gen.is_dir() and not baked, str(baked[:3]))

        started = time.monotonic()
        server = Server(server_cmd, env, home)
        try:
            init = server.send("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                                              "clientInfo": {"name": "smoke", "version": "1"}})
            info = init["result"]["serverInfo"]
            check("initialize", info["name"] == "claude-hands", f"({time.monotonic() - started:.1f}초)")
            # MAGISTER reads this to tell which claude-hands a PC has.
            check("판 번호", info.get("version") == VERSION, f"{info.get('version')!r}")
            server.send("notifications/initialized", notify=True)
            names = {t["name"] for t in server.send("tools/list")["result"]["tools"]}
            check("도구 16개", names == TOOLS, f"{len(names)}개")
            check("창 목록", "hwnd" in server.call("list_windows").lower())

            log = home / "target.log"
            target = subprocess.Popen([sys.executable, str(ROOT / "examples" / "list_target.py"), str(log)],
                                      stdout=subprocess.PIPE, text=True)
            hwnd = int(target.stdout.readline())
            time.sleep(0.5)
            try:
                fg0 = user32.GetForegroundWindow()
                attached = server.call("attach_window", hwnd=hwnd, engine="uia")
                check("UIA 로 연결", "uia" in attached.lower(), attached.splitlines()[0][:80])
                found = server.call("find_elements", query="배", role="listitem")
                ref = re.search(r"\b(e\d+)\b", found)
                check("요소 찾기", ref, found.splitlines()[0][:80] if found else "")
                done = server.call("click_element", ref=ref.group(1)) if ref else ""
                time.sleep(0.6)
                check("목록 고르기", "LB_SETCURSEL" in done, done.splitlines()[0][:80] if done else "")
                check("대상이 알림 받음", log.exists() and "WM_COMMAND id=101 code=1" in log.read_text(encoding="utf-8"))
                fg1 = user32.GetForegroundWindow()
                pid = ctypes.c_ulong()
                user32.GetWindowThreadProcessId(fg1, ctypes.byref(pid))
                check("전경을 대상에 넘기지 않음", pid.value != target.pid,
                      "(전경 그대로)" if fg1 == fg0 else "(사람이 다른 창으로 옮김)")

                other = home / "other_pc.py"
                other.write_text(OTHER_PC, encoding="utf-8")
                python = str(bundle / "python" / "python.exe")
                why = uia_attach([python, str(other), "-200"], env, home / "pc-a", hwnd)
                check("DLL 시각이 다른 PC 에서 UIA 연결", not why, why)
                why = uia_attach([python, str(other), "30"], env, home / "pc-b", hwnd)
                check("쓴 뒤 DLL 시각이 바뀌어도 UIA 연결", not why, why)

                # The installed launcher itself: npx would unpack the tgz once per server.
                installed = ([shutil.which("node"), str(bundle / "bin" / "claude-hands.cjs")]
                             if npm_mode else server_cmd)
                ready = threading.Barrier(SERVERS)
                with ThreadPoolExecutor(SERVERS) as pool:
                    whys = list(pool.map(lambda i: uia_attach(
                        [python, str(other), "60"] if i % 2 else installed, env, home / f"many-{i}", hwnd, ready),
                        range(SERVERS)))
                bad = [w for w in whys if w]
                check(f"서버 {SERVERS}개가 동시에 처음 UIA 연결", not bad, f"{SERVERS - len(bad)}개 됨 " + "".join(bad[:1]))

                with Locked(bundle) as locked:
                    refused = locked.refuses(gen)
                    why = uia_attach([python, str(other), "90"], env, home / "locked", hwnd)
                check("쓸 수 없는 폴더에서 UIA 연결", refused and not why,
                      why or ("" if refused else "폴더가 잠기지 않아 재지 못함"))
            finally:
                user32.PostMessageW(hwnd, 0x0010, 0, 0)
                target.wait(5)
        finally:
            server.close()

        doctor = subprocess.run(doctor_cmd, capture_output=True, env=env,
                                cwd=home, timeout=120)
        out = doctor.stdout.decode("utf-8", "replace")
        check("doctor", doctor.returncode == 0 and "초기화 성공" in out)

        # As the 기안 skill's fill_draft.py does: a plain script that imports claude_hands.
        script = home / "uses_hands.py"
        script.write_text("import sys, claude_hands\nsys.stdout.reconfigure(encoding='utf-8')\n"
                          "print('hands', claude_hands.__version__, sys.argv[1])\n", encoding="utf-8")
        ran = subprocess.run(script_cmd + [str(script), "인자"], capture_output=True, env=env, cwd=home, timeout=120)
        said = ran.stdout.decode("utf-8", "replace").strip()
        check("claude_hands 를 쓰는 스크립트", ran.returncode == 0 and "인자" in said,
              said or ran.stderr.decode("utf-8", "replace")[-300:])

        written = [str(p.relative_to(home)) for p in home.rglob("*")
                   if p.is_file() and p.is_relative_to(home / "appdata")]
        check("APPDATA 에 아무것도 안 씀", not written, str(written[:5]))
        after = files_of(bundle)
        added = sorted(set(after) - set(before))
        changed = sorted(k for k in before if k in after and after[k] != before[k])
        check("묶음 폴더에 새로 쓰거나 바꾼 파일 없음", not added and not changed,
              str((added + changed)[:5]))

    size = source.stat().st_size if npm_mode else sum(f.stat().st_size for f in source.rglob("*") if f.is_file())
    print(f"\n{sum(ok for ok, _ in results)}/{len(results)} 통과, 크기 {size / 2**20:.1f} MB")
    return 0 if all(ok for ok, _ in results) else 1


if __name__ == "__main__":
    sys.exit(main())
