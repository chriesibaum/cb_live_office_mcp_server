"""C3 · `cb-live-office setup`, LibreOffice on macOS.

Fake runs use a fake home (app bundle, profile) and record installs. The
live tests install into a throw-away profile with the real headless soffice,
then start LibreOffice on it and connect the Writer backend; the user's
profile is never touched.
"""

import asyncio
import io
import os
import plistlib
import shutil
import sys
import tempfile
from pathlib import Path

import pytest

from cb_live_office_mcp_server import __version__, cli, lo_extension, setup, writer
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.writer import WriterBackend

from .lo_harness import FIXTURES, PROFILE_XCU, LibreOffice

DB = "user/" + lo_extension._BUNDLE_DB


def write_extension(profile: Path, version: str, *, ident: str = lo_extension.EXTENSION_ID,
                    folder: str = "lu1.tmp_", revoked: bool = False, replace: bool = False) -> None:
    """Lay out an installed extension the way LibreOffice records it (`replace`: as the only one)."""
    ext = profile / "user/uno_packages/cache/uno_packages" / folder / "x.oxt"
    ext.mkdir(parents=True, exist_ok=True)
    (ext / "description.xml").write_text(
        '<description xmlns="http://openoffice.org/extensions/description/2006">'
        f'<identifier value="{ident}"/><version value="{version}"/></description>')
    db = profile / DB
    db.parent.mkdir(parents=True, exist_ok=True)
    entries = db.read_text().split("<!--end-->")[0] if db.exists() and not replace else (
        '<ext:extension-backend-db xmlns:ext="http://openoffice.org/extensionmanager/extension-registry/2010">')
    attr = ' revoked="true"' if revoked else ""
    entries += f'<ext:extension url="{lo_extension._CACHE_VAR}/uno_packages/{folder}/x.oxt"{attr}/>'
    db.write_text(entries + "<!--end--></ext:extension-backend-db>")


def snapshot(root: Path) -> dict[str, bytes]:
    return {str(p.relative_to(root)): p.read_bytes() for p in root.rglob("*") if p.is_file()} if root.exists() else {}


class FakeLO(setup.MacLibreOffice):
    def __init__(self, home: Path, *, app=True, version="26.2.0.3", python=True, running=False,
                 confirm=True, install_error=None):
        super().__init__(home=home)
        self.app = home / "Applications/LibreOffice.app" if app else None
        if self.app:
            (self.app / "Contents/Resources").mkdir(parents=True)
            with open(self.app / "Contents/Info.plist", "wb") as f:
                plistlib.dump({"CFBundleShortVersionString": version}, f)
            if python:
                for name in ("pythonscript.py", "pythonloader.py"):
                    (self.app / "Contents/Resources" / name).touch()
                (self.app / "Contents/Frameworks/LibreOfficePython.framework").mkdir(parents=True)
        self.is_running, self.confirm, self.install_error = running, confirm, install_error
        self.installs: list[Path] = []
        self.handed: list[Path] = []

    def find_app(self):
        return self.app

    def running(self):
        return self.is_running

    def install(self, app, oxt):
        self.installs.append(oxt)
        if self.install_error:
            raise lo_extension.InstallFailed(self.install_error)
        write_extension(self.profile, __version__, folder=f"lu{len(self.installs) + 1}.tmp_", replace=True)
        return __version__

    def hand_over(self, app, oxt):
        self.handed.append(oxt)
        if self.confirm:
            write_extension(self.profile, __version__, folder="lu9.tmp_", replace=True)
        return True


@pytest.fixture
def env(tmp_path):
    class Env:
        config = tmp_path / "config"
        out = io.StringIO()
        questions: list[str] = []
        answer = True

        def lo(self, **kw):
            return FakeLO(tmp_path / "home", **kw)

        def run(self, system, **kw):
            def ask(q):
                self.questions.append(q)
                return self.answer
            return setup.setup_libreoffice_macos(system=system, config_dir=self.config, ask=ask, out=self.out,
                                                 poll=0.01, **kw)

    return Env()


# --- installed_version ----------------------------------------------------------


def test_installed_version_reads_the_profile(tmp_path):
    assert lo_extension.installed_version(tmp_path) is None
    write_extension(tmp_path, "9.9", ident="org.other.ext", folder="a")
    write_extension(tmp_path, "0.0.0", folder="b", revoked=True)
    assert lo_extension.installed_version(tmp_path) is None
    write_extension(tmp_path, "1.2.3", folder="c")
    assert lo_extension.installed_version(tmp_path) == "1.2.3"


def test_installed_version_ignores_a_broken_registry(tmp_path):
    (tmp_path / DB).parent.mkdir(parents=True)
    (tmp_path / DB).write_text("<not xml")
    assert lo_extension.installed_version(tmp_path) is None


# --- setup_libreoffice_macos ----------------------------------------------------


def test_fresh_install_asks_once_and_verifies(env):
    lo = env.lo()
    assert env.run(lo) is True
    assert len(env.questions) == 1 and f"Install the cb-live-office extension {__version__}" in env.questions[0]
    assert lo.installs == [env.config / lo_extension.OXT_NAME] and lo.handed == []
    assert lo_extension.installed_version(lo.profile) == __version__
    out = env.out.getvalue()
    assert "26.2.0.3" in out and "Python:      yes" in out and f"{__version__} (installed)" in out
    assert "Start LibreOffice" in out


def test_older_extension_is_updated(env):
    lo = env.lo()
    write_extension(lo.profile, "0.0.0")
    env.run(lo)
    assert "from 0.0.0 to" in env.questions[0] and len(lo.installs) == 1
    assert f"{__version__} (updated)" in env.out.getvalue()


def test_current_extension_asks_nothing_and_writes_nothing(env):
    lo = env.lo()
    write_extension(lo.profile, __version__)
    before = snapshot(lo.profile)
    assert env.run(lo) is True
    assert env.questions == [] and lo.installs == [] and snapshot(lo.profile) == before
    assert f"{__version__} (installed)" in env.out.getvalue()


def test_refresh_reinstalls_same_version_only_after_libreoffice_quits(env):
    lo = env.lo(running=True)
    write_extension(lo.profile, __version__)
    with pytest.raises(setup.SetupFailed, match="LibreOffice is running"):
        env.run(lo, refresh=True)
    assert not lo.installs and not lo.handed
    lo.is_running = False
    assert env.run(lo, refresh=True) and lo.installs == [env.config / lo_extension.OXT_NAME]


@pytest.mark.parametrize("existing", [None, "0.0.0"])
def test_declining_leaves_the_profile_untouched(env, existing):
    env.answer = False
    lo = env.lo()
    if existing:
        write_extension(lo.profile, existing)
    before = snapshot(lo.profile)
    with pytest.raises(setup.SetupFailed) as failed:
        env.run(lo)
    assert "declined" in str(failed.value) and "NO_EDITOR_CONNECTED" in str(failed.value)
    assert "Extension Manager" in failed.value.render() and str(env.config / lo_extension.OXT_NAME) in \
        failed.value.render()
    assert lo.installs == [] and lo.handed == [] and snapshot(lo.profile) == before


def test_missing_libreoffice_is_skipped(env):
    assert env.run(env.lo(app=False)) is False
    assert "not found" in env.out.getvalue() and env.questions == []


@pytest.mark.parametrize("kw, message", [
    ({"version": "7.6.4.1"}, "too old"),
    ({"python": False}, "no Python script provider"),
])
def test_unsupported_install_fails_before_asking(env, kw, message):
    lo = env.lo(**kw)
    with pytest.raises(setup.SetupFailed, match=message):
        env.run(lo)
    assert env.questions == [] and lo.installs == []


def test_running_libreoffice_gets_the_file_and_setup_waits(env):
    lo = env.lo(running=True)
    env.run(lo)
    assert lo.handed == [env.config / lo_extension.OXT_NAME] and lo.installs == []
    assert "asks you to confirm" in env.questions[0]
    out = env.out.getvalue()
    assert "Confirm the installation in LibreOffice" in out and "Quit and restart LibreOffice" in out


def test_cancel_in_running_libreoffice_times_out(env):
    lo = env.lo(running=True, confirm=False)
    with pytest.raises(setup.SetupFailed, match="did not appear"):
        env.run(lo, wait=0.05)


def test_install_failure_gives_manual_steps(env):
    lo = env.lo(install_error="LibreOffice could not install the extension:\nboom")
    with pytest.raises(setup.SetupFailed) as failed:
        env.run(lo)
    assert "boom" in str(failed.value) and "Tools › Extension Manager" in failed.value.render()


async def test_without_the_extension_tools_report_no_editor_with_setup_hint(paths):
    backend = WriterBackend(writer.helper_socket(paths), call_timeout=1.0)
    d = Daemon(paths, [backend], idle_timeout=0)
    await d.start()
    try:
        with pytest.raises(OfficeError) as info:
            await d.tools.call("read", {})
    finally:
        await d.close()
    assert info.value.code is ErrorCode.NO_EDITOR_CONNECTED
    assert "cb-live-office setup" in info.value.hint


# --- CLI ----------------------------------------------------------------------


def test_cli_runs_libreoffice_even_when_word_fails(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(sys, "platform", "darwin")

    def word(**kw):
        raise setup.SetupFailed("word broke", ["fix word"])

    lo = FakeLO(tmp_path / "home")
    monkeypatch.setattr(setup, "setup_word_macos", word)
    monkeypatch.setattr(setup, "MacLibreOffice", lambda: lo)
    assert cli.main(["setup", "--yes"]) == 1
    captured = capsys.readouterr()
    assert "error: word broke" in captured.err and f"{__version__} (installed)" in captured.out
    assert lo_extension.installed_version(lo.profile) == __version__


# --- real LibreOffice, throw-away profile ----------------------------------------

REAL_APP = Path("/Applications/LibreOffice.app")
live = [
    pytest.mark.skipif(sys.platform != "darwin" or (not REAL_APP.is_dir()
                                                    and os.environ.get("CB_LIVE_OFFICE_LO_TESTS") != "1"),
                       reason="needs LibreOffice.app on macOS"),
    pytest.mark.skipif(os.environ.get("CB_LIVE_OFFICE_LO_TESTS") == "0", reason="CB_LIVE_OFFICE_LO_TESTS=0"),
]


class IsolatedLO(setup.MacLibreOffice):
    """The real app and installer, but a profile under a temporary home and never 'running'."""

    def running(self):
        return False


@pytest.fixture
def home():
    d = Path(tempfile.mkdtemp(prefix="cblo-c3-", dir="/tmp"))
    yield d
    shutil.rmtree(d, ignore_errors=True)


@pytest.mark.parametrize("_", [pytest.param(None, marks=live)])
async def test_real_install_update_and_connect(_, home, env, paths, monkeypatch):
    lo = IsolatedLO(home=home)
    (lo.profile / "user").mkdir(parents=True)
    (lo.profile / "user/registrymodifications.xcu").write_text(PROFILE_XCU)

    # An older extension is already installed.
    monkeypatch.setattr(lo_extension, "__version__", "0.0.0")
    old = lo_extension.build_oxt(home)
    assert await asyncio.to_thread(lo_extension.install_into_profile, lo.soffice(REAL_APP), lo.profile, old) == "0.0.0"
    monkeypatch.undo()
    monkeypatch.setenv("CB_LIVE_OFFICE_WRITER", "0")
    assert lo.installed_version() == "0.0.0"

    assert await asyncio.to_thread(env.run, lo) is True
    assert "from 0.0.0 to" in env.questions[0] and f"{__version__} (updated)" in env.out.getvalue()
    assert lo.installed_version() == __version__
    assert not (lo.profile / "user/Scripts").exists()  # the bootstrap script is gone

    env.questions.clear()
    assert await asyncio.to_thread(env.run, lo) is True and env.questions == []

    # One start of LibreOffice on that profile connects the Writer backend.
    office = LibreOffice(lo.soffice(REAL_APP), lo.profile, paths.dir, paths.dir / "soffice.log")
    try:
        await asyncio.to_thread(office.start, FIXTURES / "a6.fodt")
        backend = WriterBackend(writer.helper_socket(paths), call_timeout=5.0)
        d = Daemon(paths, [backend], idle_timeout=0)
        await d.start()
        try:
            assert backend.connected and backend.unsupported is None
        finally:
            await d.close()
    finally:
        office.kill()
