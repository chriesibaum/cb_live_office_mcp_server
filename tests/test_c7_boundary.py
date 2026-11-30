"""C7: the local-only boundary, checked in the shipped source.

Static scans of the package (daemon, shim, Writer helper, Word pane):
no outbound network client, one network listener on 127.0.0.1, no UNO
network connection, and no call that saves a document. The live checks
are in `test_writer_live.py` (C7 section) and
`tests/manual/c7_boundary_live.py` (the installed daemon and LibreOffice).
"""

from __future__ import annotations

import ast
import re
from pathlib import Path

from cb_live_office_mcp_server import word

PKG = Path(__file__).resolve().parents[1] / "src/cb_live_office_mcp_server"
PY = sorted(p for p in PKG.rglob("*.py") if "__pycache__" not in p.parts)
HELPER = PKG / "writer_extension/cb_live_office_helper.py"
ADDIN = sorted((PKG / "word_addin").glob("*"))

# Modules that open outbound connections or mail.
CLIENT_MODULES = {
    "urllib.request", "http.client", "requests", "httpx", "aiohttp", "smtplib", "ftplib",
    "telnetlib", "xmlrpc.client", "websockets.client", "websockets.asyncio.client", "websockets.sync.client",
}


def imports(path: Path) -> set[str]:
    found: set[str] = set()
    for node in ast.walk(ast.parse(path.read_text())):
        if isinstance(node, ast.Import):
            found |= {a.name for a in node.names}
        elif isinstance(node, ast.ImportFrom) and node.module:
            found.add(node.module)
            found |= {f"{node.module}.{a.name}" for a in node.names}
    return found


def test_scan_covers_the_daemon_helper_and_pane():
    names = {p.name for p in PY}
    assert {"daemon.py", "word.py", "writer.py", "shim.py", "cb_live_office_helper.py"} <= names
    assert {"connection.mjs", "commands.mjs", "taskpane.html"} <= {p.name for p in ADDIN}


def test_no_outbound_network_client():
    for path in PY:
        bad = {m for m in imports(path) if any(m == c or m.startswith(c + ".") for c in CLIENT_MODULES)}
        assert not bad, f"{path.name} imports {bad}"


def test_only_unix_sockets_besides_the_word_bridge():
    for path in PY:
        text = path.read_text()
        assert "AF_INET" not in text, path.name
        assert not re.search(r"\.connect\(\s*\(", text), f"{path.name}: TCP connect"
    # The one network listener is the Word bridge (websockets `serve`) on loopback.
    servers = [p.name for p in PY if "websockets.asyncio.server" in imports(p)]
    assert servers == ["word.py"]
    assert word.HOST == "127.0.0.1"
    assert re.search(r"serve\(\s*self\._handle,\s*self\.host,", (PKG / "word.py").read_text())


def test_no_uno_network_connection():
    """The helper runs in-process; nothing opens a UNO acceptor/connector (S2 used one; v1 does not)."""
    pattern = re.compile(r"--accept|accept=|urp;|com\.sun\.star\.(connection|bridge)|UnoUrlResolver|"
                         r"ooSetupConnectionURL|uno\.getComponentContext\(\)\.ServiceManager\.create.*Resolver")
    for path in PY:
        hit = pattern.search(path.read_text())
        assert hit is None, f"{path.name}: {hit.group(0) if hit else ''}"


def test_helper_never_stores_a_document():
    text = HELPER.read_text()
    for call in (r"\.store\(", r"\.storeToURL\(", r"\.storeAsURL\(", r"\.storeSelf\(", r"\.setModified\(",
                 r"\.close\(True", r"\.dispose\(\)"):
        assert not re.search(call, text), call
    assert not re.search(r"\.uno:Save", text)


def test_pane_never_saves_and_talks_only_to_its_origin():
    for path in ADDIN:
        text = path.read_text()
        assert not re.search(r"\.save\(|saveAsync|\.close\(\s*Word\.", text), path.name
        # The only literal URL is Microsoft's office.js loader, which every Office add-in needs;
        # OOXML namespace names (L1: set_link writes a package) are identifiers, never fetched.
        urls = {u for u in re.findall(r"https?://[^\s\"'`)]+", text)
                if not u.startswith(("http://schemas.openxmlformats.org/", "http://schemas.microsoft.com/office/"))}
        assert urls <= {"https://appsforoffice.microsoft.com/lib/1/hosted/office.js"}, (path.name, urls)
    connection = (PKG / "word_addin/connection.mjs").read_text()
    assert "this.deps.checkUrl" in connection and "new this.deps.WebSocket(url)" in connection
    # Both URLs come from the daemon and point at localhost.
    bridge = (PKG / "word.py").read_text()
    assert '"wssUrl": f"wss://localhost:{self.port}/ws"' in bridge
    assert '"checkUrl": f"{self.origin}/check"' in bridge


async def test_no_tool_saves_or_closes_a_document(daemon):
    names = {t["name"] for t in daemon.tools.describe()}
    assert len(names) == 16
    assert not {n for n in names if re.search(r"save|close|export|upload|accept|reject|track_changes_on", n)}
