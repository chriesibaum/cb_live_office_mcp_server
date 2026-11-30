"""C4: `cb-live-office setup --uninstall` removes what setup installed.

Word, keychain and launchd are faked; the LibreOffice removal also runs for
real on a throw-away profile.
"""

import asyncio
import io
import shutil
import sys
import tempfile
from pathlib import Path

import pytest

from cb_live_office_mcp_server import __version__, certs, cli, lo_extension, manifest, setup, uninstall

from .lo_harness import PROFILE_XCU
from .test_c3_lo_setup import REAL_APP, FakeLO, IsolatedLO, live, write_extension
from .test_c4_launchd import FakeLaunchctl

FP = "A" * 40


class FakeKeychainMac(setup.MacSystem):
    def __init__(self, home: Path, *, cas=(FP,), removable=True, running=False):
        super().__init__(home=home)
        self.cas, self.removable, self.running = list(cas), removable, running
        (self.container / "Data/Documents/wef").mkdir(parents=True)
        (self.wef_dir / manifest.MANIFEST_NAME).write_text("<x/>")

    def keychain_cas(self):
        return list(self.cas)

    def untrust_all(self, paths):
        if self.removable:
            self.cas.clear()
        return not self.cas

    def word_running(self):
        return self.running


class FakeRemoveLO(FakeLO):
    def __init__(self, home, *, remove_error=None, **kw):
        super().__init__(home, **kw)
        self.remove_error, self.removed = remove_error, 0

    def remove(self, app):
        self.removed += 1
        if self.remove_error:
            raise lo_extension.InstallFailed(self.remove_error)
        shutil.rmtree(self.profile / "user/uno_packages")
        return True


@pytest.fixture
def env(tmp_path):
    home = tmp_path / "home"

    class Env:
        word = FakeKeychainMac(home)
        lo = FakeRemoveLO(home)
        launchctl = FakeLaunchctl()
        launchd = setup.MacLaunchd(home=home, run=launchctl, uid=501)
        config = tmp_path / "config"
        stopped = []
        out = io.StringIO()
        questions: list[str] = []
        answer = True

        def systems(self):
            return uninstall.Systems(word=self.word, lo=self.lo, launchd=self.launchd,
                                     cert_paths=certs.CertPaths(self.config / "certs"), config_dir=self.config,
                                     stop_daemon=lambda: self.stopped.append(1) or 4242)

        def run(self):
            def ask(q):
                self.questions.append(q)
                return self.answer
            return uninstall.uninstall_macos(systems=self.systems(), ask=ask, out=self.out)

    e = Env()
    write_extension(e.lo.profile, __version__)
    (e.config / "certs").mkdir(parents=True)
    (e.config / "certs/ca.pem").write_text("x")
    e.launchd.plist.parent.mkdir(parents=True)
    e.launchd.plist.write_text("plist")
    e.launchctl.is_loaded = True
    e.launchd.log.parent.mkdir(parents=True)
    e.launchd.log.write_text("log")
    return e


def test_removes_everything_after_one_question(env):
    assert env.run() == []
    out = env.out.getvalue()
    assert len(env.questions) == 1
    assert f"LibreOffice extension {__version__}" in out and "1 \"cb-live-office local CA\"" in out
    assert not env.launchd.plist.exists() and not env.launchctl.is_loaded
    assert env.stopped and "stopped (pid 4242)" in out
    assert env.lo.installed_version() is None
    assert not (env.word.wef_dir / manifest.MANIFEST_NAME).exists()
    assert env.word.cas == []
    assert not env.config.exists() and not env.launchd.log.exists()
    assert "uv tool uninstall" in out


def test_declining_removes_nothing(env):
    env.answer = False
    assert env.run() == []
    assert "Nothing removed" in env.out.getvalue()
    assert env.launchd.plist.exists() and env.config.exists() and env.word.cas and not env.stopped
    assert env.lo.removed == 0 and env.lo.installed_version() == __version__


def test_running_libreoffice_fails_that_step_only(env):
    env.lo.is_running = True
    (failed,) = env.run()
    assert "LibreOffice is running" in str(failed) and "Extension Manager" in failed.render()
    assert env.lo.removed == 0 and env.lo.installed_version() == __version__
    assert not env.launchd.plist.exists() and not env.config.exists() and env.word.cas == []
    assert "uv tool uninstall" not in env.out.getvalue()


def test_lo_remove_failure_is_reported(env):
    env.lo.remove_error = "boom"
    (failed,) = env.run()
    assert "boom" in str(failed)


def test_keychain_failure_keeps_the_config_dir(env):
    env.word.removable = False
    (failed,) = env.run()
    assert "login keychain" in str(failed) and f"delete-certificate -Z {FP}" in failed.render()
    assert env.config.exists()  # a rerun still has ca.pem


class StickyLaunchctl(FakeLaunchctl):
    def __call__(self, cmd, **kw):
        if cmd[1] == "bootout":
            cmd = ["launchctl", "print"]  # bootout has no effect
        return super().__call__(cmd, **kw)


def test_stuck_login_item_is_reported(env):
    env.launchd.run = sticky = StickyLaunchctl()
    sticky.is_loaded = True
    failures = env.run()
    assert any("launchctl bootout gui/501/" in f.render() for f in failures)
    assert env.launchd.plist.exists()


def test_running_word_is_told_to_restart(env):
    env.word.running = True
    env.run()
    assert "quit and restart Word" in env.out.getvalue()


def test_nothing_installed_still_asks_and_succeeds(tmp_path):
    home = tmp_path / "home"
    word = FakeKeychainMac(home, cas=())
    (word.wef_dir / manifest.MANIFEST_NAME).unlink()
    sy = uninstall.Systems(word=word, lo=FakeRemoveLO(home), launchd=setup.MacLaunchd(home=home, run=FakeLaunchctl()),
                           cert_paths=certs.CertPaths(tmp_path / "c/certs"), config_dir=tmp_path / "c",
                           stop_daemon=lambda: None)
    out = io.StringIO()
    assert uninstall.uninstall_macos(systems=sy, ask=lambda _q: True, out=out) == []
    assert "not running" in out.getvalue()


def test_cli_uninstall_exit_code(env, monkeypatch, capsys):
    monkeypatch.setattr(sys, "platform", "darwin")
    env.word.removable = False
    systems = env.systems()
    monkeypatch.setattr(uninstall, "Systems", lambda: systems)
    assert cli.main(["setup", "--uninstall", "--yes"]) == 1
    assert "login keychain" in capsys.readouterr().err


# --- real LibreOffice, throw-away profile ----------------------------------------


@pytest.fixture
def home():
    d = Path(tempfile.mkdtemp(prefix="cblo-c4-", dir="/tmp"))
    yield d
    shutil.rmtree(d, ignore_errors=True)


@pytest.mark.parametrize("_", [pytest.param(None, marks=live)])
async def test_real_remove_from_profile(_, home):
    lo = IsolatedLO(home=home)
    (lo.profile / "user").mkdir(parents=True)
    (lo.profile / "user/registrymodifications.xcu").write_text(PROFILE_XCU)
    oxt = lo_extension.build_oxt(home)
    await asyncio.to_thread(lo_extension.install_into_profile, lo.soffice(REAL_APP), lo.profile, oxt)
    assert lo.installed_version() == __version__

    assert await asyncio.to_thread(lo.remove, REAL_APP) is True
    assert lo.installed_version() is None
    assert not (lo.profile / "user/Scripts").exists()
    assert await asyncio.to_thread(lo.remove, REAL_APP) is False  # already gone
