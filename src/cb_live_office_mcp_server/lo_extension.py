"""Build `cb-live-office.oxt`, the in-process LibreOffice helper (spec §4.1, D3, D20).

The extension's sources live in `writer_extension/` and ship in the wheel;
the `.oxt` is a zip of them built on demand, with the package version
stamped into description.xml. The helper is registered passively
(`cb_live_office.components`), so installing it never loads Python.

Installing on macOS (A6 finding): `unopkg add` cannot register the Python
component from a terminal. unopkg starts LibreOffice's `uno` binary, and
macOS kills it under the same launch constraint as LibreOffice's Python
(S2). It works from inside soffice, through the ExtensionManager, which is
what opening the `.oxt` in LibreOffice does after asking the user.
`install_into_profile` does that without a dialog: a headless soffice on
the profile runs a bootstrap user script that calls the ExtensionManager,
then quits; the script is removed afterwards. `cb-live-office setup` (C3)
and the live tests both use it. It needs a profile no soffice is running on.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree

from . import __version__

SOURCE_DIR = Path(__file__).parent / "writer_extension"
OXT_NAME = "cb-live-office.oxt"
EXTENSION_ID = "com.chriesibaum.cb-live-office"
HELPER_FILE = "cb_live_office_helper.py"
_FILES = ("META-INF/manifest.xml", "description.xml", "Jobs.xcu", "cb_live_office.components", HELPER_FILE)

DEFAULT_SOFFICE = {
    "darwin": "/Applications/LibreOffice.app/Contents/MacOS/soffice",
}


def build_oxt(dest: Path) -> Path:
    """Write the extension to `dest` (a file path or a directory) and return its path."""
    dest = Path(dest)
    if dest.is_dir():
        dest = dest / OXT_NAME
    tmp = dest.with_name(dest.name + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in _FILES:
            data = (SOURCE_DIR / name).read_bytes()
            if name == "description.xml":
                data = data.replace(b"@VERSION@", __version__.encode())
            zf.writestr(name, data)
    os.replace(tmp, dest)
    return dest


def find_soffice() -> Path | None:
    """The LibreOffice program to use: `$CB_LIVE_OFFICE_SOFFICE`, the platform default, else PATH."""
    if override := os.environ.get("CB_LIVE_OFFICE_SOFFICE"):
        return Path(override)
    default = DEFAULT_SOFFICE.get(sys.platform)
    if default and Path(default).exists():
        return Path(default)
    found = shutil.which("soffice") or shutil.which("libreoffice")
    return Path(found) if found else None


def unopkg_for(soffice: Path) -> Path:
    return soffice.with_name("unopkg")


def install_command(soffice: Path, oxt: Path, profile_url: str | None = None) -> list[str]:
    """`unopkg add` for the current user's profile, or for `profile_url` (tests)."""
    cmd = [str(unopkg_for(soffice)), "add", "--force", "--suppress-license"]
    if profile_url:
        cmd.append(f"-env:UserInstallation={profile_url}")
    return [*cmd, str(oxt)]


def open_in_libreoffice_command(oxt: Path) -> list[str]:
    """macOS: let LibreOffice's Extension Manager install the file after asking the user."""
    return ["open", "-a", "LibreOffice", str(oxt)]


def install(soffice: Path, oxt: Path, profile_url: str | None = None, timeout: float = 120) -> None:
    subprocess.run(install_command(soffice, oxt, profile_url), check=True, timeout=timeout,
                   stdin=subprocess.DEVNULL, capture_output=True)


# Runs inside soffice (LibreOffice's Python). Approves the ExtensionManager's
# questions (install, replace another version), writes "ok <id> <version>"
# (install) or "ok <id> removed"/"ok <id> absent" (remove), or a traceback,
# to the log, then quits soffice. Paths are baked in.
_SCRIPT = '''
import traceback, uno, unohelper
from com.sun.star.task import XInteractionHandler
from com.sun.star.ucb import XCommandEnvironment, XProgressHandler

OXT, LOG, ID = {oxt!r}, {log!r}, {ident!r}

class _Approve(unohelper.Base, XInteractionHandler):
    def handle(self, request):
        approve = uno.getTypeByName("com.sun.star.task.XInteractionApprove")
        for c in request.getContinuations():
            a = c.queryInterface(approve)
            if a is not None:
                a.select()
                return

class _Progress(unohelper.Base, XProgressHandler):
    def push(self, s): pass
    def update(self, s): pass
    def pop(self): pass

class _Env(unohelper.Base, XCommandEnvironment):
    def getInteractionHandler(self): return _Approve()
    def getProgressHandler(self): return _Progress()

def _add(em):
    pkg = em.addExtension(uno.systemPathToFileUrl(OXT), (), "user", None, _Env())
    return "ok " + pkg.getIdentifier().Value + " " + pkg.getVersion()

def _remove(em):
    for pkg in em.getDeployedExtensions("user", None, _Env()):
        if pkg is not None and pkg.getIdentifier().Value == ID:
            em.removeExtension(ID, pkg.getName(), "user", None, _Env())
            return "ok " + ID + " removed"
    return "ok " + ID + " absent"

def _run(action):
    ctx = uno.getComponentContext()
    try:
        result = action(ctx.getValueByName("/singletons/com.sun.star.deployment.ExtensionManager"))
    except Exception:
        result = traceback.format_exc()
    with open(LOG, "w") as f:
        f.write(result)
    ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx).terminate()

def install(*args):
    _run(_add)

def remove(*args):
    _run(_remove)

g_exportedScripts = (install, remove)
'''


class InstallFailed(RuntimeError):
    pass


def install_into_profile(soffice: Path, profile: Path, oxt: Path, *, timeout: float = 120,
                         env: dict[str, str] | None = None) -> str:
    """Install `oxt` into the LibreOffice profile `profile` (the dir holding `user/`); return its version.

    No soffice may be running on `profile`: a second soffice would hand the
    request to it. Adds one script file under `user/Scripts/python` and
    removes it (and any folder it created) afterwards.
    """
    result = _run_in_profile(soffice, profile, "install", oxt, timeout=timeout, env=env)
    parts = result.split()
    if len(parts) == 3 and parts[0] == "ok" and parts[1] == EXTENSION_ID:
        return parts[2]
    raise InstallFailed(f"LibreOffice could not install the extension:\n{result.strip()}")


def remove_from_profile(soffice: Path, profile: Path, *, timeout: float = 120,
                        env: dict[str, str] | None = None) -> bool:
    """Remove the extension from `profile`; True if it was there. Same conditions as `install_into_profile`."""
    result = _run_in_profile(soffice, profile, "remove", None, timeout=timeout, env=env)
    if result in (f"ok {EXTENSION_ID} removed", f"ok {EXTENSION_ID} absent"):
        return result.endswith("removed")
    raise InstallFailed(f"LibreOffice could not remove the extension:\n{result.strip()}")


def _run_in_profile(soffice: Path, profile: Path, action: str, oxt: Path | None, *, timeout: float,
                    env: dict[str, str] | None) -> str:
    """Run the bootstrap script's `action` in a headless soffice on `profile`; return what it logged."""
    scripts = profile / "user" / "Scripts" / "python"
    created = [d for d in (profile / "user" / "Scripts", scripts) if not d.exists()]
    name = f"cblo_setup_{uuid.uuid4().hex}.py"
    with tempfile.TemporaryDirectory(prefix="cblo-install-") as tmp:
        log = Path(tmp) / "install.log"
        try:
            scripts.mkdir(parents=True, exist_ok=True)
            (scripts / name).write_text(_SCRIPT.format(oxt=str(oxt or ""), log=str(log), ident=EXTENSION_ID),
                                        encoding="utf-8")
            try:
                subprocess.run(
                    [str(soffice), f"-env:UserInstallation={profile.as_uri()}", "--headless", "--norestore",
                     f"vnd.sun.star.script:{name}${action}?language=Python&location=user"],
                    env=env, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                    timeout=timeout, check=False,
                )
            except subprocess.TimeoutExpired:
                raise InstallFailed(f"LibreOffice did not finish within {timeout:g}s") from None
            except OSError as exc:
                raise InstallFailed(f"could not start {soffice}: {exc}") from None
        finally:
            (scripts / name).unlink(missing_ok=True)
            for d in reversed(created):
                try:
                    d.rmdir()
                except OSError:
                    pass
        return log.read_text(encoding="utf-8").strip() if log.exists() else "(the setup script did not run)"


_BUNDLE_DB = "uno_packages/cache/registry/com.sun.star.comp.deployment.bundle.PackageRegistryBackend/backenddb.xml"
_CACHE_VAR = "vnd.sun.star.expand:$UNO_USER_PACKAGES_CACHE"
_EXT_NS = "{http://openoffice.org/extensionmanager/extension-registry/2010}"
_DESC_NS = "{http://openoffice.org/extensions/description/2006}"


def installed_version(profile: Path) -> str | None:
    """Version of the cb-live-office extension in the profile's user extensions, None if absent.

    Reads LibreOffice's extension registry and the installed description.xml;
    never writes.
    """
    user = profile / "user"
    try:
        root = ElementTree.parse(user / _BUNDLE_DB).getroot()
    except (OSError, ElementTree.ParseError):
        return None
    for ext in root.iter(f"{_EXT_NS}extension"):
        url = ext.get("url", "")
        if ext.get("revoked") == "true" or not url.startswith(_CACHE_VAR):
            continue
        folder = user / "uno_packages/cache" / unquote(url[len(_CACHE_VAR):].lstrip("/"))
        try:
            desc = ElementTree.parse(folder / "description.xml").getroot()
        except (OSError, ElementTree.ParseError):
            continue
        ident, version = desc.find(f"{_DESC_NS}identifier"), desc.find(f"{_DESC_NS}version")
        if ident is not None and ident.get("value") == EXTENSION_ID and version is not None:
            return version.get("value")
    return None
