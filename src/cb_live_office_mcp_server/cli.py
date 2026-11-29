"""`cb-live-office` command line.

Subcommands are declared now so the CLI shape is fixed; those still pending
name their backlog item in the "not implemented" message.
"""

from __future__ import annotations

import argparse
import asyncio
import logging
import sys
from pathlib import Path

from . import __version__
from .model import DEFAULT_AGENT_LABEL, AgentSettings

_PENDING = {
    "setup": "C2/C3",
}


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="cb-live-office",
        description="Live Word/LibreOffice editing for AI agents over MCP.",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True, metavar="COMMAND")

    serve_p = sub.add_parser("serve", help="run the stdio MCP shim (what the agent launches)")
    serve_p.add_argument(
        "--agent-label",
        metavar="LABEL",
        help="name in agent comments and edit markers, '[LABEL] edited' "
        "(default $CB_LIVE_OFFICE_AGENT_LABEL or 'Calvin & Hobbes')",
    )
    serve_p.add_argument(
        "--mark-edits",
        choices=["comment", "none"],
        help="'comment' (default, or $CB_LIVE_OFFICE_MARK_EDITS) adds '[LABEL] edited' to each edit; "
        "'none' adds no comment",
    )
    daemon = sub.add_parser("daemon", help="control the shared daemon")
    daemon_sub = daemon.add_subparsers(dest="daemon_command", required=True, metavar="ACTION")
    run = daemon_sub.add_parser(
        "run", help="run the daemon in the foreground (serve starts it automatically)"
    )
    run.add_argument("--runtime-dir", type=Path, help=argparse.SUPPRESS)
    run.add_argument(
        "--idle-timeout",
        type=float,
        metavar="SECONDS",
        help="exit after this long with no shim or editor connected "
        "(default $CB_LIVE_OFFICE_IDLE_TIMEOUT or 600; 0 = never)",
    )
    status = daemon_sub.add_parser("status", help="show whether the daemon runs and who is connected")
    status.add_argument("--json", action="store_true", help="print machine-readable JSON")
    status.add_argument("--runtime-dir", type=Path, help=argparse.SUPPRESS)
    stop = daemon_sub.add_parser("stop", help="stop the daemon")
    stop.add_argument("--runtime-dir", type=Path, help=argparse.SUPPRESS)
    overview = sub.add_parser("status", help="show connected editors, documents and agent sessions")
    overview.add_argument("--json", action="store_true", help="print machine-readable JSON")
    overview.add_argument("--runtime-dir", type=Path, help=argparse.SUPPRESS)
    sub.add_parser("setup", help="install the certificate, Word add-in and LibreOffice extension")
    # Interim, macOS only, until C2: what a live A5 check needs.
    dev = sub.add_parser(
        "dev-word-setup", help="interim (macOS): trust the localhost certificate, sideload the Word add-in"
    )
    dev.add_argument("--no-trust", action="store_true", help="skip trusting the local CA")
    dev_lo = sub.add_parser(
        "dev-writer-setup", help="interim: build the LibreOffice extension and hand it to LibreOffice to install"
    )
    dev_lo.add_argument("--build-only", action="store_true", help="only write the .oxt and print its path")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    name = args.command if args.command != "daemon" else f"daemon {args.daemon_command}"
    if name == "serve":
        return _serve(args.agent_label, args.mark_edits)
    if name == "daemon run":
        return _daemon_run(args.runtime_dir, args.idle_timeout)
    if name == "daemon status":
        return _daemon_status(args.runtime_dir, args.json)
    if name == "status":
        return _status(args.runtime_dir, args.json)
    if name == "daemon stop":
        return _daemon_stop(args.runtime_dir)
    if name == "dev-word-setup":
        return _dev_word_setup(not args.no_trust)
    if name == "dev-writer-setup":
        return _dev_writer_setup(args.build_only)
    print(f"cb-live-office {name}: not implemented yet (backlog {_PENDING[name]})", file=sys.stderr)
    return 2


def agent_settings(label: str | None, mark_edits: str | None) -> AgentSettings:
    """Options win over the environment, which wins over the defaults."""
    import os

    from .model import ENV_AGENT_LABEL, ENV_MARK_EDITS

    return AgentSettings(
        label or os.environ.get(ENV_AGENT_LABEL) or DEFAULT_AGENT_LABEL,
        mark_edits or os.environ.get(ENV_MARK_EDITS) or "comment",
    )


def _serve(label: str | None = None, mark_edits: str | None = None) -> int:
    from .errors import InvalidRequest
    from .ipc import runtime_paths
    from .shim import serve_stdio

    try:
        settings = agent_settings(label, mark_edits)
    except InvalidRequest as exc:
        print(f"cb-live-office serve: {exc}", file=sys.stderr)
        return 2
    # stdout carries MCP messages; diagnostics go to stderr only.
    logging.basicConfig(level=logging.WARNING, stream=sys.stderr)
    asyncio.run(serve_stdio(runtime_paths(), settings))
    return 0


def _daemon_run(runtime_dir: Path | None, idle_timeout: float | None) -> int:
    from . import daemon
    from .ipc import runtime_paths

    logging.basicConfig(
        level=logging.INFO,
        stream=sys.stderr,
        format="%(asctime)s %(process)d %(levelname)s %(name)s: %(message)s",
    )
    logging.getLogger("websockets").setLevel(logging.WARNING)  # one line per HTTP request otherwise
    return daemon.run(runtime_paths(runtime_dir), idle_timeout=idle_timeout)


def _daemon_status(runtime_dir: Path | None, as_json: bool) -> int:
    """Exit 0 if the daemon runs, 1 if not. Never starts one."""
    import json

    from . import control
    from .ipc import runtime_paths

    paths = runtime_paths(runtime_dir)
    try:
        info = control.status(paths)
    except (control.NotRunning, TimeoutError, OSError) as exc:
        pid = control.lock_holder(paths)
        if pid is not None:
            print(f"daemon (pid {pid}) holds the lock but does not answer: {exc}", file=sys.stderr)
            return 1
        print(json.dumps({"running": False}) if as_json else "daemon not running")
        return 1
    print(json.dumps({"running": True, **info}) if as_json else control.format_status(info))
    return 0


def _status(runtime_dir: Path | None, as_json: bool) -> int:
    """Editors, documents and sessions (B11). Exit 0 if the daemon runs, 1 if not; never starts one."""
    import json

    from . import control
    from .ipc import runtime_paths

    paths = runtime_paths(runtime_dir)
    try:
        info = control.status(paths)
    except (control.NotRunning, TimeoutError, OSError) as exc:
        if control.lock_holder(paths) is not None:
            print(f"daemon holds the lock but does not answer: {exc}", file=sys.stderr)
            return 1
        print(json.dumps({"running": False}) if as_json else
              "daemon not running: no editors or agent sessions connected")
        return 1
    if as_json:
        keys = ("backends", "documents", "sessions")
        print(json.dumps({"running": True, **{k: info.get(k) for k in keys}}))
    else:
        print(control.format_overview(info))
    return 0


def _daemon_stop(runtime_dir: Path | None) -> int:
    from . import control
    from .ipc import runtime_paths

    try:
        pid = control.stop(runtime_paths(runtime_dir))
    except TimeoutError as exc:
        print(f"cb-live-office daemon stop: {exc}", file=sys.stderr)
        return 1
    print("daemon not running" if pid is None else f"daemon stopped (pid {pid})")
    return 0


def _dev_word_setup(trust: bool) -> int:
    """macOS: create and trust the localhost certificate, sideload the manifest.

    Interim helper for checking A5 in real Word; `cb-live-office setup` (C2)
    replaces it with proper error handling and Windows support.
    """
    import os
    import subprocess

    from . import certs, manifest, word

    if sys.platform != "darwin":
        print("dev-word-setup supports macOS only (see backlog C2)", file=sys.stderr)
        return 2
    paths = certs.ensure_certs(certs.default_cert_paths())
    print(f"certificate: {paths.cert}")
    if certs.is_trusted(paths):
        print("trusted:     yes")
    elif trust:
        print("trusting the local CA (macOS asks for your login password)...")
        if subprocess.run(certs.trust_command(paths)).returncode != 0 or not certs.is_trusted(paths):
            print("trusting the CA failed; run manually:\n  " + " ".join(certs.trust_command(paths)),
                  file=sys.stderr)
            return 1
        print("trusted:     yes")
    else:
        print("trusted:     no (run without --no-trust)")
    port = int(os.environ.get(word.ENV_WORD_PORT) or word.DEFAULT_PORT)
    target = manifest.sideload_macos(f"https://localhost:{port}")
    print(f"manifest:    {target}")
    print("Restart Word, then Home › Add-ins › More Add-ins › My Add-ins › Developer Add-ins › "
          f"{manifest.DISPLAY_NAME}.")
    return 0


def _dev_writer_setup(build_only: bool) -> int:
    """Build cb-live-office.oxt into the config dir and install it for the current user.

    Interim helper for checking A6 in a real LibreOffice until `setup` (C3).
    macOS opens the file in LibreOffice, whose Extension Manager asks the user
    (unopkg cannot register Python components there); elsewhere `unopkg add`.
    """
    import subprocess

    from . import lo_extension
    from .certs import config_dir

    target = config_dir()
    target.mkdir(parents=True, exist_ok=True)
    oxt = lo_extension.build_oxt(target)
    print(f"extension:   {oxt}")
    if build_only:
        return 0
    if sys.platform == "darwin":
        cmd = lo_extension.open_in_libreoffice_command(oxt)
    else:
        soffice = lo_extension.find_soffice()
        if soffice is None:
            print("LibreOffice not found; set CB_LIVE_OFFICE_SOFFICE", file=sys.stderr)
            return 1
        cmd = lo_extension.install_command(soffice, oxt)
    if subprocess.run(cmd).returncode != 0:
        print("installing failed; run manually:\n  " + " ".join(cmd), file=sys.stderr)
        return 1
    print("Confirm the installation in LibreOffice if it asks, then quit and restart LibreOffice.")
    return 0
