"""C4: `setup` keeps the daemon running through a per-user launchd agent (D47).

launchctl is faked; one test loads a real agent under a throw-away label.
"""

import io
import os
import plistlib
import shutil
import subprocess
import sys
import time

import pytest

from cb_live_office_mcp_server import setup
from cb_live_office_mcp_server.ipc import ENV_RUNTIME_DIR


class FakeLaunchctl:
    def __init__(self, bootstrap_ok=True):
        self.bootstrap_ok, self.is_loaded, self.calls = bootstrap_ok, False, []

    def __call__(self, cmd, **_kw):
        self.calls.append(cmd[1])
        code = 0
        if cmd[1] == "print":
            code = 0 if self.is_loaded else 113
        elif cmd[1] == "bootout":
            self.is_loaded = False
        elif cmd[1] == "bootstrap":
            self.is_loaded = self.bootstrap_ok
            code = 0 if self.bootstrap_ok else 5
        return subprocess.CompletedProcess(cmd, code, b"", b"")


@pytest.fixture
def env(tmp_path, monkeypatch):
    monkeypatch.setenv(ENV_RUNTIME_DIR, str(tmp_path / "rt"))
    fake = FakeLaunchctl()
    system = setup.MacLaunchd(home=tmp_path, run=fake, uid=501)
    return system, fake


def run(system, ask=lambda _q: True, executable="/venv/bin/python"):
    out = io.StringIO()
    result = setup.setup_daemon_macos(system=system, executable=executable, ask=ask, out=out)
    return result, out.getvalue()


def test_install_writes_plist_and_loads(env, tmp_path):
    system, fake = env
    asked = []
    ok, out = run(system, ask=lambda q: asked.append(q) or True)
    assert ok and asked and "installed, loaded" in out
    plist = plistlib.loads(system.plist.read_bytes())
    assert plist["Label"] == setup.LAUNCH_LABEL
    assert plist["ProgramArguments"] == ["/venv/bin/python", "-m", "cb_live_office_mcp_server",
                                         "daemon", "run", "--idle-timeout", "0"]
    assert plist["EnvironmentVariables"][ENV_RUNTIME_DIR] == str(tmp_path / "rt")
    assert plist["RunAtLoad"] and plist["KeepAlive"]
    assert plist["StandardErrorPath"] == str(tmp_path / "Library/Logs/cb-live-office.log")
    assert fake.calls[-2:] == ["bootstrap", "print"]


def test_decline_leaves_nothing(env):
    system, fake = env
    ok, out = run(system, ask=lambda _q: False)
    assert not ok and "declined" in out and "daemon run" in out
    assert not system.plist.exists()
    assert "bootstrap" not in fake.calls


def test_unchanged_and_loaded_is_a_no_op(env):
    system, fake = env
    run(system)
    fake.calls.clear()
    ok, out = run(system, ask=lambda _q: pytest.fail("asked again"))
    assert ok and "(loaded)" in out
    assert fake.calls == ["print"]


def test_new_interpreter_updates_without_asking(env):
    system, fake = env
    run(system)
    ok, out = run(system, ask=lambda _q: pytest.fail("asked again"), executable="/other/bin/python")
    assert ok and "updated, loaded" in out
    assert plistlib.loads(system.plist.read_bytes())["ProgramArguments"][0] == "/other/bin/python"
    assert fake.calls[-4:] == ["bootout", "print", "bootstrap", "print"]


def test_unloaded_agent_is_reloaded(env):
    system, fake = env
    run(system)
    fake.is_loaded = False
    ok, out = run(system, ask=lambda _q: pytest.fail("asked again"))
    assert ok and fake.is_loaded


class SlowBootout(FakeLaunchctl):
    """Like launchd: the job lingers for a few calls after bootout, and bootstrap fails meanwhile."""

    def __init__(self):
        super().__init__()
        self.lingering = 0

    def __call__(self, cmd, **kw):
        if cmd[1] == "bootout" and self.is_loaded:
            self.lingering = 3
            return subprocess.CompletedProcess(cmd, 0, b"", b"")
        if self.lingering:
            self.lingering -= 1
            self.calls.append(cmd[1])
            code = 0 if cmd[1] == "print" else 5
            if not self.lingering:
                self.is_loaded = False
            return subprocess.CompletedProcess(cmd, code, b"", b"")
        return super().__call__(cmd, **kw)


def test_update_waits_for_the_old_job_to_go(tmp_path, monkeypatch):
    monkeypatch.setenv(ENV_RUNTIME_DIR, str(tmp_path / "rt"))
    fake = SlowBootout()
    system = setup.MacLaunchd(home=tmp_path, run=fake, uid=501)
    monkeypatch.setattr(system, "load", lambda: setup.MacLaunchd.load(system, poll=0.01))
    run(system)
    ok, out = run(system, executable="/other/bin/python")
    assert ok and "updated, loaded" in out and fake.is_loaded


def test_bootstrap_failure_gives_manual_steps(env, monkeypatch):
    system, fake = env
    fake.bootstrap_ok = False
    monkeypatch.setattr(system, "load", lambda: setup.MacLaunchd.load(system, timeout=0.05, poll=0.01))
    with pytest.raises(setup.SetupFailed) as exc:
        run(system)
    text = exc.value.render()
    assert "launchctl bootstrap gui/501" in text and "daemon run" in text


def test_overrides_are_passed_on(env, monkeypatch):
    system, _ = env
    monkeypatch.setenv("CB_LIVE_OFFICE_WORD_PORT", "47999")
    run(system)
    assert plistlib.loads(system.plist.read_bytes())["EnvironmentVariables"]["CB_LIVE_OFFICE_WORD_PORT"] == "47999"


@pytest.mark.skipif(sys.platform != "darwin" or shutil.which("launchctl") is None, reason="macOS launchd")
def test_real_launchd_runs_the_daemon(tmp_path, monkeypatch, paths):
    """A real agent under a test label starts the daemon on a private runtime dir, and restarts it after `stop`."""
    rt = paths.dir
    monkeypatch.setenv(ENV_RUNTIME_DIR, str(rt))
    monkeypatch.setenv("CB_LIVE_OFFICE_WORD_PORT", "47931")
    monkeypatch.setattr(setup, "LAUNCH_LABEL", f"com.chriesibaum.cb-live-office.test{os.getpid()}")
    monkeypatch.setattr(setup, "LAUNCH_THROTTLE", 1)
    system = setup.MacLaunchd(home=tmp_path)

    def daemon_pid(timeout=20):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            if paths.lock.exists() and paths.socket.exists() and (text := paths.lock.read_text().strip()):
                return int(text)
            time.sleep(0.2)
        pytest.fail(f"daemon did not start; log:\n{system.log.read_text() if system.log.exists() else ''}")

    try:
        ok, _ = run(system, executable=sys.executable)
        assert ok and system.loaded()
        first = daemon_pid()
        cli = [sys.executable, "-m", "cb_live_office_mcp_server", "daemon"]
        subprocess.run([*cli, "stop", "--runtime-dir", str(rt)], check=True, capture_output=True)
        deadline = time.monotonic() + 20
        while (pid := daemon_pid()) == first and time.monotonic() < deadline:
            time.sleep(0.2)
        assert pid != first
    finally:
        subprocess.run(["launchctl", "bootout", system.target], capture_output=True)
