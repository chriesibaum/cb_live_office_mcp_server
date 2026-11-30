"""Isolated LibreOffice for the A6 live tests.

Builds `cb-live-office.oxt`, installs it into a throw-away profile through
LibreOffice's own ExtensionManager (`lo_extension.install_into_profile`,
because `unopkg` cannot register Python components on macOS), then starts
soffice on that profile with the runtime dir pointed at the test's directory. The user's running LibreOffice and profile
are never touched: a different `UserInstallation` is a separate soffice.
"""

from __future__ import annotations

import os
import signal
import subprocess
import time
from pathlib import Path

from cb_live_office_mcp_server import lo_extension
from cb_live_office_mcp_server.ipc import ENV_RUNTIME_DIR

FIXTURES = Path(__file__).parent / "fixtures"

PROFILE_XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema">
<item oor:path="/org.openoffice.UserProfile/Data"><prop oor:name="givenname" oor:op="fuse"><value>A6</value></prop></item>
<item oor:path="/org.openoffice.UserProfile/Data"><prop oor:name="sn" oor:op="fuse"><value>Tester</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="FirstRun" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="ShowTipOfTheDay" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Setup/Office"><prop oor:name="ooSetupInstCompleted" oor:op="fuse"><value>true</value></prop></item>
</oor:items>
"""

class LibreOfficeUnavailable(RuntimeError):
    pass


def make_profile(root: Path, soffice: Path, *, timeout: float = 120) -> Path:
    """A fresh LibreOffice profile with the cb-live-office extension installed."""
    profile = root / "profile"
    (profile / "user").mkdir(parents=True)
    (profile / "user" / "registrymodifications.xcu").write_text(PROFILE_XCU)
    oxt = lo_extension.build_oxt(root)
    try:
        lo_extension.install_into_profile(soffice, profile, oxt, timeout=timeout)
    except lo_extension.InstallFailed as exc:
        raise LibreOfficeUnavailable(f"installing the extension failed:\n{exc}") from None
    return profile


class LibreOffice:
    """One isolated soffice process on `profile`, its helper socket in `runtime_dir`."""

    def __init__(self, soffice: Path, profile: Path, runtime_dir: Path, log: Path) -> None:
        self.soffice, self.profile, self.runtime_dir, self.log = soffice, profile, runtime_dir, log
        self.proc: subprocess.Popen[bytes] | None = None

    @property
    def socket(self) -> Path:
        return self.runtime_dir / "lo-helper.sock"

    def start(self, *documents: Path, timeout: float = 60, headless: bool = True, as_new: bool = True) -> None:
        """`as_new`: open each file as a new unsaved document (-n); otherwise open the file itself."""
        self.socket.unlink(missing_ok=True)
        cmd = [str(self.soffice), f"-env:UserInstallation={self.profile.as_uri()}", "--norestore"]
        if headless:
            cmd.append("--headless")
        for doc in documents:
            cmd += ["-n", str(doc)] if as_new else [str(doc)]  # -n: unsaved copy, like the S2 harness
        env = dict(os.environ, **{ENV_RUNTIME_DIR: str(self.runtime_dir)})
        with self.log.open("ab") as out:
            self.proc = subprocess.Popen(cmd, env=env, stdin=subprocess.DEVNULL, stdout=out, stderr=out)
        deadline = time.monotonic() + timeout
        while not self.socket.exists():
            if self.proc.poll() is not None:
                raise LibreOfficeUnavailable(f"soffice exited with {self.proc.returncode}: {self.log.read_text()}")
            if time.monotonic() > deadline:
                self.kill()
                raise LibreOfficeUnavailable(f"the helper did not start: {self.log.read_text()}")
            time.sleep(0.1)

    @property
    def pid(self) -> int:
        assert self.proc is not None
        return self.proc.pid

    def quit(self, timeout: float = 30) -> None:
        """Quit like the user does: soffice handles SIGTERM by terminating the desktop."""
        if self.proc is None or self.proc.poll() is not None:
            return
        self.proc.send_signal(signal.SIGTERM)
        try:
            self.proc.wait(timeout)
        except subprocess.TimeoutExpired:
            self.kill()

    def freeze(self) -> None:
        os.kill(self.pid, signal.SIGSTOP)

    def kill(self) -> None:
        if self.proc is None or self.proc.poll() is not None:
            return
        self.proc.kill()
        self.proc.wait(10)
