"""C5 manual check: the agent cursor in desktop Writer's status bar.

Starts a visible LibreOffice on a throw-away profile with the extension
(tests/lo_harness.py; the user's profile and running LibreOffice are not
touched), opens the B1 fixture and shows the cursor states. Answer y/n for
each one you see in the window's status bar. Prints one line per check.

Run (macOS, LibreOffice installed):
    uv run python tests/manual/writer_c5_status_live.py
Not collected by pytest.
"""

import asyncio
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from cb_live_office_mcp_server import lo_extension, writer  # noqa: E402
from cb_live_office_mcp_server.cursor import CursorState, location_of  # noqa: E402
from cb_live_office_mcp_server.daemon import Daemon  # noqa: E402
from cb_live_office_mcp_server.ipc import RuntimePaths  # noqa: E402
from cb_live_office_mcp_server.model import AgentSettings, ParagraphTarget, paragraph_hash  # noqa: E402
from cb_live_office_mcp_server.writer import WriterBackend  # noqa: E402
from tests.lo_harness import FIXTURES, LibreOffice, make_profile  # noqa: E402

results = []


def check(name, ok, detail=""):
    results.append(ok)
    print(f"{'PASS' if ok else 'FAIL'}  {name}{'  -- ' + str(detail) if detail else ''}", flush=True)


async def ask(question):
    answer = await asyncio.to_thread(input, f"  {question} [y/n] ")
    return answer.strip().lower().startswith("y")


async def main():
    soffice = lo_extension.find_soffice()
    if soffice is None or not soffice.exists():
        print("LibreOffice is not installed")
        return 1
    root = Path(tempfile.mkdtemp(prefix="cblo-c5-", dir="/tmp"))
    paths = RuntimePaths(root / "rt")
    paths.dir.mkdir(mode=0o700)
    lo = LibreOffice(soffice, make_profile(root, soffice), paths.dir, root / "soffice.log")
    daemon = None
    try:
        await asyncio.to_thread(lo.start, FIXTURES / "b1.fodt", headless=False)
        backend = WriterBackend(writer.helper_socket(paths))
        daemon = Daemon(paths, [backend], idle_timeout=0)
        await daemon.start()
        for _ in range(300):
            if daemon.registry.documents():
                break
            await asyncio.sleep(0.1)
        doc = daemon.registry.resolve("lo1")
        paras = (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["paragraphs"]
        print("Writer is open on the B1 fixture; watch the status bar at the bottom of its window.", flush=True)

        for state in ("queued", "running"):
            cursor = CursorState("Hobbes", "edit", state, location_of(paras, 3))
            await backend.show_cursor(doc.key, cursor)
            check(f"status bar shows {state}", await ask(f"Does the status bar show “{cursor.text}”?"))
        await backend.show_cursor(doc.key, None)
        check("status bar cleared", await ask("Is the agent text gone from the status bar?"))

        daemon.cursors.idle = 3
        target = ParagraphTarget(3, paragraph_hash("Run the installer."))
        async with daemon.cursors.edit(doc, "Hobbes", "edit", target) as e:
            daemon.cursors.running(e)
            print("  a held edit shows the cursor, which clears after 3 s idle ...", flush=True)
            await asyncio.sleep(5)
            check("idle cursor cleared", await ask("Did the agent text appear and then disappear by itself?"))

        await daemon.tools.call("replace_text", {"document": "lo1", "old": "installer", "within_paragraph": 3,
                                                 "new": "setup"}, AgentSettings("Hobbes"))
        check("tracked edit visible, status bar clear", await ask(
            "Is “installer” struck through, “setup” inserted with a “[Hobbes] edited” comment, "
            "and the status bar free of agent text?"))
    finally:
        if daemon is not None:
            await daemon.close()
        lo.kill()
        shutil.rmtree(root, ignore_errors=True)
    print(f"{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
