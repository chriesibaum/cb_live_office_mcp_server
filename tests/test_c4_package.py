"""C4: the built distribution carries everything `setup` and `serve` need.

Builds the wheel and sdist with `uv build` and checks their contents, and
that the committed pane build (`word_addin/`) matches `addin/src/`.
"""

import shutil
import subprocess
import tarfile
import zipfile
from pathlib import Path

import pytest

from cb_live_office_mcp_server import lo_extension

ROOT = Path(__file__).resolve().parents[1]
PKG = ROOT / "src" / "cb_live_office_mcp_server"
ADDIN = ROOT / "addin"

needs_uv = pytest.mark.skipif(shutil.which("uv") is None, reason="uv not installed")


@pytest.fixture(scope="module")
def dist(tmp_path_factory) -> Path:
    if shutil.which("uv") is None:
        pytest.skip("uv not installed")
    out = tmp_path_factory.mktemp("dist")
    subprocess.run(["uv", "build", "-q", "-o", str(out), str(ROOT)], check=True)
    return out


def package_files(sub: str) -> set[str]:
    return {
        p.relative_to(PKG).as_posix()
        for p in (PKG / sub).rglob("*")
        if p.is_file() and "__pycache__" not in p.parts
    }


@needs_uv
def test_wheel_has_pane_assets_and_extension_sources(dist):
    (whl,) = dist.glob("*.whl")
    names = set(zipfile.ZipFile(whl).namelist())
    wanted = package_files("word_addin") | package_files("writer_extension")
    assert {"word_addin/taskpane.html", "writer_extension/description.xml"} <= wanted
    assert {f"cb_live_office_mcp_server/{n}" for n in wanted} <= names
    assert "cb_live_office_mcp_server/manifest.py" in names
    assert any(n.endswith("licenses/LICENSE") for n in names)
    entry = zipfile.ZipFile(whl).read(next(n for n in names if n.endswith("entry_points.txt")))
    assert b"cb-live-office = cb_live_office_mcp_server.cli:main" in entry


@needs_uv
def test_wheel_metadata_is_apache(dist):
    (whl,) = dist.glob("*.whl")
    zf = zipfile.ZipFile(whl)
    meta = zf.read(next(n for n in zf.namelist() if n.endswith("METADATA"))).decode()
    assert "License-Expression: Apache-2.0" in meta


@needs_uv
def test_sdist_is_lean_and_rebuildable(dist):
    (sdist,) = dist.glob("*.tar.gz")
    names = [n.split("/", 1)[1] for n in tarfile.open(sdist).getnames() if "/" in n]
    assert not [n for n in names if n.startswith(("spike/", "tests/", "addin/node_modules/"))]
    assert not [n for n in names if "__pycache__" in n or n.endswith(".pyc")]
    assert "src/cb_live_office_mcp_server/word_addin/taskpane.mjs" in names
    assert "addin/src/taskpane.mts" in names


def test_oxt_builds_from_package_sources(tmp_path):
    oxt = lo_extension.build_oxt(tmp_path)
    names = set(zipfile.ZipFile(oxt).namelist())
    assert {"description.xml", "META-INF/manifest.xml", "cb_live_office_helper.py"} <= names


@pytest.mark.skipif(not (ADDIN / "node_modules" / ".bin" / "tsc").exists(), reason="addin deps not installed")
def test_committed_pane_build_is_current(tmp_path):
    subprocess.run(
        [str(ADDIN / "node_modules" / ".bin" / "tsc"), "-p", str(ADDIN / "tsconfig.json"), "--outDir", str(tmp_path)],
        check=True,
    )
    built = {p.name: p.read_text() for p in tmp_path.glob("*.mjs")}
    shipped = {p.name: p.read_text() for p in (PKG / "word_addin").glob("*.mjs")}
    assert built == shipped, "run `npm run build` in addin/"
