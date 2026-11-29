"""Build `cb-live-office.oxt`, the in-process LibreOffice helper (spec §4.1, D3, D20).

The extension's sources live in `writer_extension/` and ship in the wheel;
the `.oxt` is a zip of them built on demand, with the package version
stamped into description.xml. The helper is registered passively
(`cb_live_office.components`), so installing it never loads Python.

Installing on macOS (A6 finding): `unopkg add` cannot register the Python
component from a terminal. unopkg starts LibreOffice's `uno` binary, and
macOS kills it under the same launch constraint as LibreOffice's Python
(S2). It works from inside soffice, through the ExtensionManager, which is
what opening the `.oxt` in LibreOffice does after asking the user. The
tests use a headless soffice with a throw-away profile. `dev-writer-setup`
is the interim installer until `cb-live-office setup` (C3).
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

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
