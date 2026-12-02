"""Opt-in smoke test of the installed Word add-in and stdio MCP server."""

import asyncio
import ctypes
import json
import plistlib
import shutil
import subprocess
import sys
import uuid
from pathlib import Path
from typing import Any

from mcp import Client, StdioServerParameters
from mcp_types import TextContent

from .word_c6_qualify import comments, osa, paras, revisions, set_tracking

WORD_PLIST = Path("/Applications/Microsoft Word.app/Contents/Info.plist")
LABEL = "Word smoke test"
MCP_TIMEOUT = 15
PANE_TIMEOUT = 30

# These are native Word controls, not elements in the add-in's HTML.
AX = r'''
on matchesLabel(elementRef, labels)
    tell application "System Events"
        return (name of elementRef is in labels) or ¬
            (description of elementRef is in labels) or (title of elementRef is in labels)
    end tell
end matchesLabel

on centerOf(elementRef)
    tell application "System Events"
        set {x, y} to position of elementRef
        set {w, h} to size of elementRef
        if w < 1 or h < 1 then error "Word control has no visible bounds"
        return "point:" & (x + w div 2 as text) & "," & (y + h div 2 as text)
    end tell
end centerOf

on pressNamed(containerRef, labels)
    tell application "System Events"
        set allItems to get entire contents of containerRef
        repeat with itemRef in allItems
            if role of itemRef is in {"AXButton", "AXRadioButton", "AXTab", "AXMenuItem", "AXPopUpButton", "AXMenuButton", "AXLink"} then
                if my matchesLabel(itemRef, labels) then
                    if labels is {"CB Live Office"} and "AXPress" is not in (name of every action of itemRef) then
                        return my centerOf(itemRef)
                    end if
                    click itemRef
                    return true
                end if
            end if
        end repeat
    end tell
    return false
end pressNamed

on run argv
    set actionName to item 1 of argv
    set fixtureName to item 2 of argv
    if fixtureName is not "" then
        tell application "Microsoft Word"
            if (count of documents) = 0 then error "Word has no active document"
            if name of active document is not fixtureName then error "Word's active document is not the fixture"
        end tell
    end if
    tell application "System Events" to tell process "Microsoft Word"
        if not frontmost then error "Word is not frontmost (or the Mac is locked)"
        repeat with windowRef in windows
            if (subrole of windowRef is in {"AXDialog", "AXSystemDialog"}) or ¬
                (exists sheet of windowRef) then error "Unexpected Word dialog or sheet"
        end repeat
        if fixtureName is not "" then
            if not (exists front window) then error "Word has no front window"
            if name of front window does not start with fixtureName then error "Word's front window is not the fixture"
        end if
        if actionName is "check" then return true
        if actionName is "undo" then
            set undoItem to menu item 1 of menu 1 of menu bar item "Edit" of menu bar 1
            if not enabled of undoItem then error "Word's Undo command is disabled; the document may not have focus"
            keystroke "z" using command down
            return true
        else if actionName is "focus-document" then
            set allItems to get entire contents of front window
            repeat with itemRef in allItems
                if role of itemRef is "AXLayoutArea" and description of itemRef is fixtureName then
                    set viewport to value of attribute "AXParent" of itemRef
                    if role of viewport is not "AXScrollArea" then error "Cannot identify the document viewport"
                    return my centerOf(viewport)
                end if
            end repeat
            return false
        else
            return my pressNamed(front window, items 3 thru -1 of argv)
        end if
    end tell
end run
'''


def require(condition: bool, message: str) -> None:
    if not condition:
        raise RuntimeError(message)


def describe(exc: Exception) -> str:
    if isinstance(exc, ExceptionGroup):
        return "; ".join(describe(child) for child in exc.exceptions)
    return f"{type(exc).__name__}: {exc}"


def ui(action: str, fixture: str = "", *labels: str) -> bool:
    result = subprocess.run(
        ["osascript", "-", action, fixture, *labels], input=AX,
        capture_output=True, text=True, timeout=10,
    )
    require(result.returncode == 0, f"Word UI {action}: {result.stderr.strip()}")
    answer = result.stdout.strip()
    if answer.startswith("point:"):
        ui("check", fixture)
        click_point(*map(float, answer.removeprefix("point:").split(",")))
        return True
    require(answer in {"true", "false"}, f"Word UI {action}: unexpected reply {answer!r}")
    return answer == "true"


def click_point(x: float, y: float) -> None:
    """Some Word add-in tiles expose frame coordinates but no AXPress action."""
    class Point(ctypes.Structure):
        _fields_ = [("x", ctypes.c_double), ("y", ctypes.c_double)]

    graphics = ctypes.CDLL("/System/Library/Frameworks/CoreGraphics.framework/CoreGraphics")
    foundation = ctypes.CDLL("/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation")
    graphics.CGPreflightPostEventAccess.restype = ctypes.c_bool
    require(graphics.CGPreflightPostEventAccess(), "Accessibility permission to click Word is missing")
    create = graphics.CGEventCreateMouseEvent
    create.argtypes = [ctypes.c_void_p, ctypes.c_uint32, Point, ctypes.c_uint32]
    create.restype = ctypes.c_void_p
    graphics.CGEventPost.argtypes = [ctypes.c_uint32, ctypes.c_void_p]
    graphics.CGEventPost.restype = None
    foundation.CFRelease.argtypes = [ctypes.c_void_p]
    foundation.CFRelease.restype = None
    for event_type in (1, 2):  # kCGEventLeftMouseDown, kCGEventLeftMouseUp
        event = create(None, event_type, Point(x, y), 0)
        if not event:
            raise RuntimeError("could not create the Word pointer event")
        try:
            graphics.CGEventPost(0, event)  # kCGHIDEventTap
        finally:
            foundation.CFRelease(event)


def quote(text: str) -> str:
    return '"' + text.replace("\\", "\\\\").replace('"', '\\"') + '"'


def require_unsaved() -> None:
    require(osa("get saved of active document") == "false" and
            osa("get path of active document") == "", "fixture is not unsaved")


def open_pane(fixture: str) -> None:
    if ui("click", fixture, "CB Live Office"):
        return
    add_ins = ("Add-ins", "Add\N{NON-BREAKING HYPHEN}ins")
    if not ui("click", fixture, *add_ins):
        require(ui("click", fixture, "Home"), "Word has no Home tab")
        if ui("click", fixture, "CB Live Office"):
            return
        require(ui("click", fixture, *add_ins), "Word Home tab has no Add-ins control")
    require(ui("click", fixture, "CB Live Office"),
            "CB Live Office is not available in Word's installed Add-ins menu")


async def tool(client: Client, name: str, **args: Any) -> Any:
    response = await client.call_tool(name, args, read_timeout_seconds=MCP_TIMEOUT)
    if len(response.content) != 1 or not isinstance(response.content[0], TextContent):
        raise RuntimeError(f"{name}: expected one MCP text result")
    data = json.loads(response.content[0].text)
    if response.is_error:
        if name == "list_documents" and data.get("code") == "NO_EDITOR_CONNECTED":
            return []
        raise RuntimeError(f"{name}: {data}")
    return data


async def document_ids(client: Client) -> set[str]:
    return {entry["id"] for entry in await tool(client, "list_documents") if entry["editor"] == "word"}


async def read_lines(client: Client, document: str) -> list[str]:
    read = await tool(client, "read", document=document, format="json")
    require(read["document"] == document, "read returned a different document ID")
    return [paragraph["text"] for paragraph in read["paragraphs"]]


async def wait_for_pane(
    client: Client, fixture: str, baseline: set[str], *, closed_id: str | None = None,
) -> str | None:
    try:
        async with asyncio.timeout(PANE_TIMEOUT):
            while True:
                ui("check", fixture)
                docs = await document_ids(client)
                if closed_id is not None:
                    if closed_id not in docs:
                        return None
                elif candidates := docs - baseline:
                    require(len(candidates) == 1, "more than one new Word pane appeared")
                    return candidates.pop()
                await asyncio.sleep(0.5)
    except TimeoutError as exc:
        state = "disconnect" if closed_id is not None else "connect"
        raise RuntimeError(f"Word pane did not {state} within {PANE_TIMEOUT}s") from exc


def close_fixture(fixture: str, token: str) -> None:
    # Never close the active document by implication, even on failure. Refuse
    # to discard if this name now points to a different or saved document.
    document = f"document {quote(fixture)}"
    osa(f'''if exists {document} then
        if path of {document} is not "" then error "Fixture was saved; leaving it open"
        set bodyText to content of text object of {document}
        if not (bodyText begins with "{token}" or bodyText is return or bodyText is "") then
            error "Cannot identify fixture for cleanup; leaving it open"
        end if
        close {document} saving no
    end if''')
    require(osa(f"exists {document}") == "false", "fixture is still open after cleanup")


async def main() -> int:
    if sys.platform != "darwin":
        print("FAIL prerequisites: this smoke test requires macOS", file=sys.stderr)
        return 1
    step = "prerequisites"
    fixture = ""
    token = f"word-smoke-{uuid.uuid4().hex}"
    old, new = f"{token} before", f"{token} after"
    versions = f"macOS {subprocess.check_output(['sw_vers', '-productVersion'], text=True).strip()}"
    try:
        versions += f" ({subprocess.check_output(['sw_vers', '-buildVersion'], text=True).strip()})"
        with WORD_PLIST.open("rb") as file:
            info = plistlib.load(file)
        versions += f", Word {info['CFBundleShortVersionString']} ({info['CFBundleVersion']})"
        print(versions, flush=True)
        command = shutil.which("cb-live-office")
        if command is None:
            raise RuntimeError("installed cb-live-office executable is not on PATH")
        params = StdioServerParameters(command=command, args=[
            "serve", "--agent-label", LABEL, "--mark-edits", "comment",
        ])
        async with Client(params, read_timeout_seconds=MCP_TIMEOUT) as client:
            baseline = await document_ids(client)
            step = "create and read unsaved fixture"
            osa("activate")
            ui("check")
            fixture = osa('''
                set existingNames to name of every document
                set fixtureDoc to make new document
                set fixtureName to name of fixtureDoc
                if fixtureName is in existingNames then error "New document name is ambiguous"
                return fixtureName
            ''')
            ui("check", fixture)
            set_tracking(False)
            osa(f'type text selection text "{old}"')
            require(paras() == [old] and not comments() and revisions() == 0,
                    "Word fixture did not start with one untracked line and no comments")
            require_unsaved()
            open_pane(fixture)
            document = await wait_for_pane(client, fixture, baseline)
            if document is None:
                raise RuntimeError("no connected fixture ID")
            require(await read_lines(client, document) == [old], "MCP did not read the exact fixture text")
            ui("check", fixture)
            print(f"PASS {step}", flush=True)

            step = "tracked replacement and marker"
            require(await read_lines(client, document) == [old], "MCP target no longer matches the fixture")
            ui("check", fixture)
            require(paras() == [old], "active Word text no longer matches the fixture")
            set_tracking(True)
            require(osa("get track revisions of active document") == "true", "Track Changes did not turn on")
            result = await tool(client, "replace_text", document=document, old=old, new=new, track=True)
            require(result["document"] == document and result["tracked"] is True and
                    bool(result["marker_comment_id"]),
                    "replace_text did not report a tracked edit with a marker on the fixture")
            require(await read_lines(client, document) == [new], "replacement text was not visible")
            ui("check", fixture)
            require(revisions() >= 2, "Word did not record insertion and deletion revisions")
            require([text for text, _ in comments()] == [f"[{LABEL}] edited"],
                    "Word did not show exactly one edit-marker comment")
            require_unsaved()
            print(f"PASS {step}", flush=True)

            step = "one Cmd+Z"
            require(ui("focus-document", fixture), "could not focus the fixture editing area")
            ui("undo", fixture)
            deadline = asyncio.get_running_loop().time() + 3
            while True:
                ui("check", fixture)
                restored = paras() == [old]
                comment_count, revision_count = len(comments()), revisions()
                if restored and comment_count == revision_count == 0:
                    break
                if asyncio.get_running_loop().time() >= deadline:
                    raise RuntimeError(f"after one Cmd+Z: text restored={restored}, "
                                       f"comments={comment_count}, revisions={revision_count}")
                await asyncio.sleep(0.1)
            require(await read_lines(client, document) == [old], "MCP did not see the restored text")
            require_unsaved()
            print(f"PASS {step}", flush=True)

            step = "close and reopen pane"
            require(ui("click", fixture, "Close CB Live Office"), "no Close CB Live Office control found")
            await wait_for_pane(client, fixture, baseline, closed_id=document)
            open_pane(fixture)
            reopened = await wait_for_pane(client, fixture, baseline)
            if reopened is None:
                raise RuntimeError("no reopened fixture ID")
            require(reopened != document, "the reopened pane did not get a new ID")
            require(await read_lines(client, reopened) == [old], "reopened pane did not read the original text")
            ui("check", fixture)
            require_unsaved()
            print(f"PASS {step}", flush=True)
    except Exception as exc:
        print(f"FAIL {step} ({versions}): {describe(exc)}", file=sys.stderr, flush=True)
        status = 1
    else:
        status = 0
    finally:
        if fixture:
            try:
                close_fixture(fixture, token)
                print("PASS discard fixture", flush=True)
            except Exception as exc:
                print(f"FAIL discard fixture ({versions}): {type(exc).__name__}: {exc}",
                      file=sys.stderr, flush=True)
                status = 1
    return status


if __name__ == "__main__":
    raise SystemExit(asyncio.run(main()))
