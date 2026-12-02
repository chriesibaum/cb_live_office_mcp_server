"""`cb-live-office setup`: Word (C2) and LibreOffice (C3), macOS for now.

Word: find Word, create (or renew) the localhost certificate, trust the CA in
the login keychain after asking, sideload the manifest into Word's `wef`
folder. LibreOffice: find LibreOffice.app (version, bundled Python), read the
extension version from the user profile, and after asking install or update
it. Daemon (when Word is installed): after asking, a launchd agent keeps the
daemon running from login, so the Word pane loads before any agent starts
(D47). Any step that fails raises `SetupFailed` with manual steps; setup never
claims success it has not checked (D32). Windows and Linux are still pending.

System access goes through `MacSystem`, `MacLibreOffice` and `MacLaunchd`, so tests can
replace it.
"""

from __future__ import annotations

import os
import plistlib
import re
import shutil
import subprocess
import sys
import time
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import TextIO

from . import __version__, certs, lo_extension, manifest

WORD_BUNDLE_ID = "com.microsoft.Word"
WORD_PROCESS = "Microsoft Word"
RENEW_WITHIN = 30 * 24 * 3600  # renew certificates expiring within 30 days
ADDIN_PATH = "Home › Add-ins › More Add-ins › My Add-ins › Developer Add-ins"


class SetupFailed(Exception):
    def __init__(self, message: str, steps: list[str]):
        super().__init__(message)
        self.steps = steps

    def render(self) -> str:
        lines = [f"error: {self}", "Manual steps:"]
        lines += [f"  {i}. {step}" for i, step in enumerate(self.steps, 1)]
        return "\n".join(lines)


@dataclass
class MacSystem:
    """What setup touches on macOS. Paths and commands are overridable for tests."""

    home: Path = field(default_factory=Path.home)
    run: Callable[..., subprocess.CompletedProcess] = subprocess.run

    @property
    def container(self) -> Path:
        return self.home / "Library/Containers" / WORD_BUNDLE_ID

    @property
    def wef_dir(self) -> Path:
        return self.container / "Data/Documents/wef"

    def find_word(self) -> Path | None:
        for base in (Path("/Applications"), self.home / "Applications"):
            if (app := base / "Microsoft Word.app").is_dir():
                return app
        res = self.run(["mdfind", f"kMDItemCFBundleIdentifier == '{WORD_BUNDLE_ID}'"],
                       capture_output=True, text=True)
        found = [Path(p) for p in res.stdout.splitlines() if p.endswith(".app")] if res.returncode == 0 else []
        return found[0] if found else None

    def word_version(self, app: Path) -> str | None:
        try:
            with open(app / "Contents/Info.plist", "rb") as f:
                return plistlib.load(f).get("CFBundleShortVersionString")
        except (OSError, plistlib.InvalidFileException):
            return None

    def word_running(self) -> bool:
        return self.run(["pgrep", "-x", WORD_PROCESS], capture_output=True).returncode == 0

    def is_trusted(self, paths: certs.CertPaths) -> bool:
        return self.run(certs.verify_command(paths), capture_output=True).returncode == 0

    def trust(self, paths: certs.CertPaths) -> bool:
        return self.run(certs.trust_command(paths)).returncode == 0

    def untrust(self, ca_cert: Path) -> bool:
        """Remove a replaced CA's trust and certificate. True once it is gone from the keychain."""
        fingerprint = certs.sha1(ca_cert)
        for cmd in certs.untrust_commands(ca_cert, fingerprint):
            self.run(cmd, capture_output=True)  # either may find nothing left to remove
        res = self.run(certs.in_keychain_command(certs.CA_NAME), capture_output=True, text=True)
        return res.returncode == 0 and fingerprint not in res.stdout

    def keychain_cas(self) -> list[str]:
        """SHA-1s of every cb-live-office CA in the login keychain."""
        res = self.run(certs.in_keychain_command(certs.CA_NAME), capture_output=True, text=True)
        return re.findall(r"SHA-1 hash: ([0-9A-F]{40})", res.stdout) if res.returncode == 0 else []

    def untrust_all(self, paths: certs.CertPaths) -> bool:
        """Remove every cb-live-office CA (trust setting and certificate). True once none is left."""
        for ca in [paths.ca_cert, *paths.replaced_cas()]:
            if ca.is_file():
                self.run(["security", "remove-trusted-cert", str(ca)], capture_output=True)
        for fingerprint in self.keychain_cas():
            self.run(certs.untrust_commands(paths.ca_cert, fingerprint)[1], capture_output=True)
        return not self.keychain_cas()


def ask_tty(question: str) -> bool:
    """y/N on the terminal; no terminal means no."""
    if not sys.stdin.isatty():
        return False
    try:
        return input(f"{question} [y/N] ").strip().lower() in ("y", "yes")
    except EOFError:
        return False


def setup_word_macos(
    *,
    base_url: str,
    system: MacSystem | None = None,
    cert_paths: certs.CertPaths | None = None,
    config_dir: Path | None = None,
    ask: Callable[[str], bool] = ask_tty,
    out: TextIO | None = None,
) -> bool:
    """Set up Word on macOS. True when done, False when Word is not installed.

    Raises SetupFailed with manual steps if a step fails or the user declines.
    """
    system = system or MacSystem()
    cert_paths = cert_paths or certs.default_cert_paths()
    config_dir = config_dir or certs.config_dir()
    out = out or sys.stdout

    def say(label: str, text: str) -> None:
        print(f"  {label + ':':<13}{text}", file=out)

    print("Word", file=out)
    app = system.find_word()
    if app is None:
        say("Word", "not found, skipped (install Microsoft Word and rerun setup)")
        return False
    version = system.word_version(app)
    say("Word", f"{app}" + (f" ({version})" if version else ""))
    say("Trust model", "Use the Word bridge only where all local users are trusted; "
        "pairing does not authenticate the OS user.")

    renewed = _ensure_certificate(cert_paths, say)
    _ensure_trust(cert_paths, system, ask, say)
    _remove_replaced_cas(cert_paths, system, say, out)
    _sideload(base_url, system, config_dir, say)

    if renewed:
        print("  The certificate was renewed: run `cb-live-office daemon stop` "
              "so the daemon loads it on its next start.", file=out)
    start = "Quit and restart Word" if system.word_running() else "Start Word"
    print(f"  Next: {start}, open a document and choose {ADDIN_PATH} › {manifest.DISPLAY_NAME}"
          f" (afterwards, until Word quits: {manifest.DISPLAY_NAME} on the Home tab).", file=out)
    return True


def _ensure_certificate(paths: certs.CertPaths, say: Callable[[str, str], None]) -> bool:
    """Create or renew the certificate. True if an existing leaf was replaced."""
    try:
        existed = paths.exist()
        if existed and not certs.valid_for(paths.ca_cert, RENEW_WITHIN):
            certs.replace_ca(paths)
            say("certificate", f"{paths.cert} (CA expired, recreated)")
            return True
        if existed and not certs.valid_for(paths.cert, RENEW_WITHIN):
            certs.renew_leaf(paths)
            say("certificate", f"{paths.cert} (renewed)")
            return True
        certs.ensure_certs(paths)
        say("certificate", f"{paths.cert}" + ("" if existed else " (created)"))
        return False
    except (certs.CertificateError, OSError) as exc:
        raise SetupFailed(
            f"could not create the localhost certificate: {exc}",
            [
                "Make sure `openssl` runs in Terminal (`openssl version`); macOS ships it as /usr/bin/openssl.",
                f"Make sure {paths.dir} is writable, or set CB_LIVE_OFFICE_CONFIG_DIR to a writable folder.",
                "Rerun `cb-live-office setup`.",
            ],
        ) from None


def _trust_steps(paths: certs.CertPaths) -> list[str]:
    return [
        f"Open Keychain Access, choose File › Import Items… and import {paths.ca_cert} into the "
        "\"login\" keychain.",
        f"Double-click \"{certs.common_name(paths.ca_cert)}\", open Trust and set "
        "\"Secure Sockets Layer (SSL)\" to \"Always Trust\"; close the window and enter your password.",
        "Or in Terminal: " + " ".join(_quote(a) for a in certs.trust_command(paths)),
        "Rerun `cb-live-office setup` to check.",
    ]


def _ensure_trust(paths: certs.CertPaths, system: MacSystem, ask: Callable[[str], bool],
                  say: Callable[[str, str], None]) -> None:
    if system.is_trusted(paths):
        say("trusted", "yes")
        return
    question = ("Word only loads the task pane over HTTPS from a trusted certificate. "
                "Trust the cb-live-office local CA for your user (macOS asks for your password)?")
    if not ask(question):
        raise SetupFailed("certificate trust declined; Word cannot load the task pane without it",
                          _trust_steps(paths))
    if not system.trust(paths):
        raise SetupFailed("macOS did not trust the CA (password prompt cancelled or denied)",
                          _trust_steps(paths))
    if not system.is_trusted(paths):
        raise SetupFailed("the CA was added, but macOS still does not trust the localhost certificate",
                          _trust_steps(paths))
    say("trusted", "yes")


def _remove_replaced_cas(paths: certs.CertPaths, system: MacSystem,
                         say: Callable[[str, str], None], out: TextIO) -> None:
    """Untrust CAs this setup replaced, once their successor is trusted. A failure only warns."""
    for old in paths.replaced_cas():
        name = certs.common_name(old)
        try:
            fingerprint = certs.sha1(old)
        except certs.CertificateError:
            old.unlink()  # unreadable, so nothing to match in the keychain
            continue
        if system.untrust(old):
            old.unlink()
            say("old CA", f"removed \"{name}\"")
            continue
        commands = "\n    ".join(" ".join(_quote(a) for a in cmd)
                                  for cmd in certs.untrust_commands(old, fingerprint))
        print(f"  warning: could not remove the replaced CA \"{name}\" from the login keychain "
              f"(setup retries next time).\n  Delete it in Keychain Access (login › Certificates), "
              f"or in Terminal:\n    {commands}", file=out)


def _sideload(base_url: str, system: MacSystem, config_dir: Path,
              say: Callable[[str, str], None]) -> Path:
    """Write the manifest to the config dir, then copy it into Word's wef folder."""
    xml = manifest.render_manifest(base_url)
    source = config_dir / manifest.MANIFEST_NAME
    try:
        config_dir.mkdir(parents=True, exist_ok=True)
        source.write_text(xml, encoding="utf-8")
    except OSError as exc:
        raise SetupFailed(f"could not write the manifest: {exc}", [
            f"Make sure {config_dir} is writable, or set CB_LIVE_OFFICE_CONFIG_DIR to a writable folder.",
            "Rerun `cb-live-office setup`.",
        ]) from None
    if not system.container.is_dir():
        raise SetupFailed(
            f"Word's data folder {system.container} does not exist yet",
            ["Start Word once and quit it, so macOS creates its data folder.", "Rerun `cb-live-office setup`."],
        )
    target = system.wef_dir / manifest.MANIFEST_NAME
    try:
        system.wef_dir.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(source, target)
        ok = target.read_text(encoding="utf-8") == xml
    except OSError as exc:
        ok, reason = False, str(exc)
    else:
        reason = "the copy differs from the manifest"
    if not ok:
        raise SetupFailed(f"could not sideload the Word add-in into {system.wef_dir}: {reason}", [
            "In Finder press ⇧⌘G and go to " + str(system.wef_dir.parent) + " (create a folder \"wef\" there "
            "if missing).",
            f"Copy {source} into the wef folder.",
            "If macOS blocked access to Word's data, allow your terminal under System Settings › Privacy & "
            "Security › App Management (or Full Disk Access) and rerun `cb-live-office setup`.",
        ])
    say("add-in", str(target))
    return target


LO_BUNDLE_ID = "org.libreoffice.script"
LO_APP = "LibreOffice.app"
LO_PROCESS = "soffice"
LO_INSTALL_WAIT = 180.0  # seconds a running LibreOffice gets for the user to confirm
LO_DOWNLOAD = "https://www.libreoffice.org/download/"


@dataclass
class MacLibreOffice:
    """What the LibreOffice part touches on macOS. Overridable for tests."""

    home: Path = field(default_factory=Path.home)
    run: Callable[..., subprocess.CompletedProcess] = subprocess.run

    @property
    def profile(self) -> Path:
        """LibreOffice's default user profile (`UserInstallation`), the folder holding `user/`."""
        return self.home / "Library/Application Support/LibreOffice/4"

    def find_app(self) -> Path | None:
        for base in (Path("/Applications"), self.home / "Applications"):
            if (app := base / LO_APP).is_dir():
                return app
        res = self.run(["mdfind", f"kMDItemCFBundleIdentifier == '{LO_BUNDLE_ID}'"],
                       capture_output=True, text=True)
        found = [Path(p) for p in res.stdout.splitlines() if p.endswith("/" + LO_APP)] if res.returncode == 0 else []
        return found[0] if found else None

    def version(self, app: Path) -> str | None:
        try:
            with open(app / "Contents/Info.plist", "rb") as f:
                return plistlib.load(f).get("CFBundleShortVersionString")
        except (OSError, plistlib.InvalidFileException):
            return None

    def soffice(self, app: Path) -> Path:
        return app / "Contents/MacOS/soffice"

    def has_python(self, app: Path) -> bool:
        """The Python script provider and UNO loader ship inside the app on macOS."""
        res = app / "Contents/Resources"
        return all(p.exists() for p in (res / "pythonscript.py", res / "pythonloader.py",
                                        app / "Contents/Frameworks/LibreOfficePython.framework"))

    def running(self) -> bool:
        return self.run(["pgrep", "-x", LO_PROCESS], capture_output=True).returncode == 0

    def installed_version(self) -> str | None:
        return lo_extension.installed_version(self.profile)

    def install(self, app: Path, oxt: Path) -> str:
        """Install with a headless soffice on the profile (LibreOffice must not be running)."""
        return lo_extension.install_into_profile(self.soffice(app), self.profile, oxt)

    def remove(self, app: Path) -> bool:
        """Remove with a headless soffice on the profile (LibreOffice must not be running)."""
        return lo_extension.remove_from_profile(self.soffice(app), self.profile)

    def hand_over(self, app: Path, oxt: Path) -> bool:
        """Open the `.oxt` in the running LibreOffice, whose Extension Manager asks the user."""
        return self.run(["open", "-a", str(app), str(oxt)], capture_output=True).returncode == 0


def _lo_manual_steps(oxt: Path | None) -> list[str]:
    file = str(oxt) if oxt else "the .oxt from `cb-live-office dev-writer-setup --build-only`"
    return [
        f"In LibreOffice choose Tools › Extension Manager… › Add… and pick {file}.",
        "Confirm the installation, then quit and restart LibreOffice.",
        "Rerun `cb-live-office setup` to check.",
    ]


def setup_libreoffice_macos(
    *,
    system: MacLibreOffice | None = None,
    config_dir: Path | None = None,
    ask: Callable[[str], bool] = ask_tty,
    out: TextIO | None = None,
    wait: float = LO_INSTALL_WAIT,
    poll: float = 1.0,
    refresh: bool = False,
) -> bool:
    """Set up LibreOffice on macOS. True when done, False when LibreOffice is not installed.

    The profile is only written after the user agrees. Raises SetupFailed with
    manual steps if a check or the installation fails, or the user declines.
    """
    from .writer import MIN_LIBREOFFICE, parse_version

    system = system or MacLibreOffice()
    config_dir = config_dir or certs.config_dir()
    out = out or sys.stdout

    def say(label: str, text: str) -> None:
        print(f"  {label + ':':<13}{text}", file=out)

    print("LibreOffice", file=out)
    app = system.find_app()
    if app is None:
        say("LibreOffice", f"not found, skipped (install LibreOffice from {LO_DOWNLOAD} and rerun setup)")
        return False
    version = system.version(app)
    say("LibreOffice", f"{app}" + (f" ({version})" if version else ""))
    need = ".".join(map(str, MIN_LIBREOFFICE))
    if version is None or parse_version(version)[:2] < MIN_LIBREOFFICE:
        raise SetupFailed(f"LibreOffice {version or '(unknown version)'} is too old; cb-live-office needs {need} "
                          "or newer", [f"Install LibreOffice {need} or newer from {LO_DOWNLOAD}.",
                                       "Rerun `cb-live-office setup`."])
    if not system.has_python(app):
        raise SetupFailed(f"{app} has no Python script provider", [
            f"Reinstall LibreOffice from {LO_DOWNLOAD} (the macOS app bundles Python).",
            "Rerun `cb-live-office setup`."])
    say("Python", "yes")

    installed = system.installed_version()
    if installed == __version__ and not refresh:
        say("extension", f"{__version__} (installed)")
        _lo_next(system, out, changed=False)
        return True

    if refresh and system.running():
        raise SetupFailed("LibreOffice is running", ["Save your documents, quit LibreOffice and rerun the update."])

    try:
        config_dir.mkdir(parents=True, exist_ok=True)
        oxt = lo_extension.build_oxt(config_dir)
    except OSError as exc:
        raise SetupFailed(f"could not write the LibreOffice extension: {exc}", [
            f"Make sure {config_dir} is writable, or set CB_LIVE_OFFICE_CONFIG_DIR to a writable folder.",
            "Rerun `cb-live-office setup`."]) from None
    action = f"Update the cb-live-office extension from {installed} to {__version__}" if installed else \
        f"Install the cb-live-office extension {__version__}"
    running = system.running()
    where = ("LibreOffice is running and asks you to confirm" if running
             else "setup runs LibreOffice in the background for this")
    question = f"Writer tools need a helper extension in LibreOffice. {action} into your LibreOffice profile ({where})?"
    if not ask(question):
        raise SetupFailed("installing the LibreOffice extension was declined; Writer tools report "
                          "NO_EDITOR_CONNECTED until it is installed", _lo_manual_steps(oxt))

    if running:
        if not system.hand_over(app, oxt):
            raise SetupFailed("could not open the extension in LibreOffice", _lo_manual_steps(oxt))
        print("  Confirm the installation in LibreOffice (OK, then accept the license if asked).", file=out)
        deadline = time.monotonic() + wait
        while (got := system.installed_version()) != __version__ and time.monotonic() < deadline:
            time.sleep(poll)
        if got != __version__:
            raise SetupFailed(f"the extension {__version__} did not appear in the LibreOffice profile within "
                              f"{wait:g}s (cancelled in LibreOffice?)", _lo_manual_steps(oxt))
    else:
        try:
            got = system.install(app, oxt)
        except lo_extension.InstallFailed as exc:
            raise SetupFailed(str(exc), _lo_manual_steps(oxt)) from None
        if got != __version__ or system.installed_version() != __version__:
            raise SetupFailed(f"LibreOffice reported version {got}, but the profile does not list "
                              f"{__version__}", _lo_manual_steps(oxt))
    say("extension", f"{__version__} ({'updated' if installed else 'installed'})")
    _lo_next(system, out, changed=True)
    return True


def _lo_next(system: MacLibreOffice, out: TextIO, *, changed: bool) -> None:
    if system.running():
        if changed:
            print("  Next: Quit and restart LibreOffice, then open a Writer document.", file=out)
        return
    print("  Next: Start LibreOffice and open a Writer document.", file=out)


def _quote(arg: str) -> str:
    return f"'{arg}'" if any(c in arg for c in " \"'") else arg


def base_url() -> str:
    from .word import DEFAULT_PORT, ENV_WORD_PORT

    return f"https://localhost:{int(os.environ.get(ENV_WORD_PORT) or DEFAULT_PORT)}"


LAUNCH_LABEL = "com.chriesibaum.cb-live-office"
LAUNCH_THROTTLE = 30  # seconds between restarts, e.g. while a shim-started daemon holds the lock


@dataclass
class MacLaunchd:
    """The per-user launchd agent that keeps the daemon up (D47). Overridable for tests."""

    home: Path = field(default_factory=Path.home)
    run: Callable[..., subprocess.CompletedProcess] = subprocess.run
    uid: int = field(default_factory=os.getuid)

    @property
    def plist(self) -> Path:
        return self.home / "Library/LaunchAgents" / f"{LAUNCH_LABEL}.plist"

    @property
    def log(self) -> Path:
        return self.home / "Library/Logs/cb-live-office.log"

    @property
    def target(self) -> str:
        return f"gui/{self.uid}/{LAUNCH_LABEL}"

    def loaded(self) -> bool:
        return self.run(["launchctl", "print", self.target], capture_output=True).returncode == 0

    def unload(self) -> None:
        self.run(["launchctl", "bootout", self.target], capture_output=True)

    def load(self, timeout: float = 10.0, poll: float = 0.2) -> bool:
        """(Re)load the agent; a loaded one is stopped first, so it starts on the new plist.

        `bootout` returns before launchd has removed the job, and a `bootstrap`
        sent meanwhile fails, so wait for the job to go and retry until `timeout`.
        """
        self.unload()
        deadline = time.monotonic() + timeout
        while True:
            if not self.loaded() and self.run(["launchctl", "bootstrap", f"gui/{self.uid}", str(self.plist)],
                                              capture_output=True).returncode == 0:
                return True
            if time.monotonic() >= deadline:
                return False
            time.sleep(poll)


def launch_agent_plist(executable: str, env: dict[str, str], log: Path) -> bytes:
    """`daemon run` with no idle timeout, at login and again whenever it exits."""
    return plistlib.dumps({
        "Label": LAUNCH_LABEL,
        "ProgramArguments": [executable, "-m", "cb_live_office_mcp_server", "daemon", "run",
                             "--idle-timeout", "0"],
        "EnvironmentVariables": env,
        "RunAtLoad": True,
        "KeepAlive": True,
        "ThrottleInterval": LAUNCH_THROTTLE,
        "ProcessType": "Background",
        "StandardOutPath": str(log),
        "StandardErrorPath": str(log),
    })


def _launch_env() -> dict[str, str]:
    """Pin the runtime dir the shims use, and pass on overrides that change what the daemon serves."""
    from .ipc import ENV_RUNTIME_DIR, default_runtime_dir
    from .word import ENV_WORD, ENV_WORD_PORT
    from .writer import ENV_WRITER

    env = {ENV_RUNTIME_DIR: str(default_runtime_dir())}
    for name in (certs.ENV_CONFIG_DIR, ENV_WORD_PORT, ENV_WORD, ENV_WRITER):
        if value := os.environ.get(name):
            env[name] = value
    return env


def setup_daemon_macos(
    *,
    system: MacLaunchd | None = None,
    executable: str | None = None,
    ask: Callable[[str], bool] = ask_tty,
    out: TextIO | None = None,
) -> bool:
    """Install the launchd agent so the Word pane loads before any agent runs. True when it is loaded.

    Asks before the first install; an existing agent is updated without asking.
    Declining is not a failure. Raises SetupFailed if launchd refuses the agent.
    """
    system = system or MacLaunchd()
    out = out or sys.stdout

    def say(label: str, text: str) -> None:
        print(f"  {label + ':':<13}{text}", file=out)

    print("Daemon", file=out)
    xml = launch_agent_plist(executable or sys.executable, _launch_env(), system.log)
    exists = system.plist.is_file()
    if exists and system.plist.read_bytes() == xml and system.loaded():
        say("login item", f"{system.plist} (loaded)")
        return True
    if not exists:
        question = ("Word loads the task pane from the cb-live-office daemon, which otherwise only runs "
                    "while an agent does. Start the daemon at login and keep it running?")
        if not ask(question):
            say("login item", "not installed (declined)")
            print("  Start an agent, or run `cb-live-office daemon run`, before opening the Word pane.",
                  file=out)
            return False
    try:
        system.plist.parent.mkdir(parents=True, exist_ok=True)
        system.log.parent.mkdir(parents=True, exist_ok=True)
        system.plist.write_bytes(xml)
    except OSError as exc:
        raise SetupFailed(f"could not write the launchd agent: {exc}", [
            f"Make sure {system.plist.parent} is writable and rerun `cb-live-office setup`.",
        ]) from None
    if not system.load() or not system.loaded():
        raise SetupFailed("launchd did not load the daemon's agent", [
            f"Run `launchctl bootstrap gui/{system.uid} {_quote(str(system.plist))}`.",
            f"If that fails, see {system.log}, or run `cb-live-office daemon run` before opening the Word pane.",
        ])
    say("login item", f"{system.plist} ({'updated' if exists else 'installed'}, loaded)")
    return True
