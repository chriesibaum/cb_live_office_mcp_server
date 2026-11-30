"""`cb-live-office setup --uninstall`: undo what `setup` did, macOS for now (C4).

Lists what is there, asks once, then removes in this order: the launchd
agent, the running daemon, the LibreOffice extension, the Word manifest in
`wef`, every cb-live-office CA in the login keychain, the config dir
(certificates, manifest, `.oxt`) and the daemon log. Each step that fails
is reported with manual steps and the rest still run. The config dir stays
while a CA could not be removed, so a rerun can retry with its file.
The package itself stays: remove it with `pipx uninstall` or `uv tool uninstall`.
"""

from __future__ import annotations

import shutil
import sys
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import TextIO

from . import certs, control, lo_extension, manifest
from .ipc import runtime_paths
from .setup import SetupFailed, MacLaunchd, MacLibreOffice, MacSystem, ask_tty, _quote


@dataclass
class Systems:
    word: MacSystem = field(default_factory=MacSystem)
    lo: MacLibreOffice = field(default_factory=MacLibreOffice)
    launchd: MacLaunchd = field(default_factory=MacLaunchd)
    cert_paths: certs.CertPaths = field(default_factory=certs.default_cert_paths)
    config_dir: Path = field(default_factory=certs.config_dir)
    stop_daemon: Callable[[], int | None] = field(default_factory=lambda: lambda: control.stop(runtime_paths()))


def uninstall_macos(*, systems: Systems | None = None, ask: Callable[[str], bool] = ask_tty,
                    out: TextIO | None = None) -> list[SetupFailed]:
    """Remove what setup installed. Returns the steps that failed (empty when all is gone or declined)."""
    sy = systems or Systems()
    out = out or sys.stdout

    def say(label: str, text: str) -> None:
        print(f"  {label + ':':<13}{text}", file=out)

    wef = sy.word.wef_dir / manifest.MANIFEST_NAME
    lo_version = sy.lo.installed_version()
    cas = sy.word.keychain_cas()
    found = [
        ("login item", sy.launchd.plist, sy.launchd.plist.exists() or sy.launchd.loaded()),
        ("extension", f"LibreOffice extension {lo_version}", lo_version is not None),
        ("add-in", wef, wef.exists()),
        ("keychain", f"{len(cas)} \"{certs.CA_NAME}\" certificate(s)", bool(cas)),
        ("config", sy.config_dir, sy.config_dir.exists()),
        ("log", sy.launchd.log, sy.launchd.log.exists()),
    ]
    found = [(label, what) for label, what, there in found if there]
    print("Uninstall", file=out)
    for label, what in found:
        say(label, str(what))
    say("daemon", "stopped if running")
    if not ask("Remove all of this and stop the cb-live-office daemon?"):
        print("  Nothing removed.", file=out)
        return []

    failed: list[SetupFailed] = []

    def step(fn: Callable[[], None]) -> bool:
        try:
            fn()
            return True
        except SetupFailed as exc:
            failed.append(exc)
            return False

    def login_item() -> None:
        sy.launchd.unload()
        if sy.launchd.loaded():
            raise SetupFailed("launchd still has the daemon's agent loaded",
                              [f"Run `launchctl bootout {sy.launchd.target}`."])
        sy.launchd.plist.unlink(missing_ok=True)
        say("login item", "removed")

    def daemon() -> None:
        try:
            pid = sy.stop_daemon()
        except (TimeoutError, OSError) as exc:
            raise SetupFailed(f"could not stop the daemon: {exc}",
                              ["Run `cb-live-office daemon stop`, or end the `daemon run` process."]) from None
        say("daemon", "not running" if pid is None else f"stopped (pid {pid})")

    def extension() -> None:
        if sy.lo.installed_version() is None:
            return
        steps = ["In LibreOffice choose Tools › Extension Manager…, select CB Live Office and choose Remove.",
                 "Or quit LibreOffice and rerun `cb-live-office setup --uninstall`."]
        if sy.lo.running():
            raise SetupFailed("LibreOffice is running, so setup cannot remove its extension", steps)
        app = sy.lo.find_app()
        if app is None:
            raise SetupFailed("LibreOffice.app not found, so setup cannot remove its extension", steps)
        try:
            sy.lo.remove(app)
        except lo_extension.InstallFailed as exc:
            raise SetupFailed(str(exc), steps) from None
        if sy.lo.installed_version() is not None:
            raise SetupFailed("the LibreOffice profile still lists the extension", steps)
        say("extension", "removed")

    def addin() -> None:
        try:
            wef.unlink(missing_ok=True)
        except OSError as exc:
            raise SetupFailed(f"could not remove {wef}: {exc}",
                              [f"Delete {wef} in Finder (⇧⌘G goes to the folder)."]) from None
        say("add-in", "removed" + (" (quit and restart Word to drop it)" if sy.word.word_running() else ""))

    def keychain() -> None:
        if not sy.word.keychain_cas():
            return
        if not sy.word.untrust_all(sy.cert_paths):
            keychain_file = str(Path.home() / "Library/Keychains/login.keychain-db")
            commands = "\n    ".join(f"security delete-certificate -Z {fp} {_quote(keychain_file)}"
                                     for fp in sy.word.keychain_cas())
            raise SetupFailed(f"could not remove the \"{certs.CA_NAME}\" certificate from the login keychain", [
                f"Delete it in Keychain Access (login › Certificates), or in Terminal:\n    {commands}",
                "Rerun `cb-live-office setup --uninstall`."])
        say("keychain", "removed")

    def files() -> None:
        for path in (sy.config_dir, sy.launchd.log):
            try:
                if path.is_dir():
                    shutil.rmtree(path)
                else:
                    path.unlink(missing_ok=True)
            except OSError as exc:
                raise SetupFailed(f"could not remove {path}: {exc}", [f"Delete {path} in Finder."]) from None
        say("files", "removed")

    step(login_item)
    step(daemon)
    step(extension)
    step(addin)
    if step(keychain):
        step(files)
    if not failed:
        print("  Done. Remove the package with `pipx uninstall cb-live-office-mcp-server` "
              "or `uv tool uninstall cb-live-office-mcp-server`.", file=out)
    return failed
