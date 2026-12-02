#!/usr/bin/env python3
"""Refresh the current user's CB Live Office uv tool from this checkout."""

import argparse
import json
import os
from pathlib import Path
import plistlib
import shutil
import subprocess
import sys
import time


ROOT = Path(__file__).resolve().parents[1]
LABEL = "com.chriesibaum.cb-live-office"


def output(*args):
    return subprocess.check_output(args, text=True).strip()


def loaded(target):
    return subprocess.run(["launchctl", "print", target], capture_output=True).returncode == 0


def wait_unloaded(target):
    for _ in range(50):
        if not loaded(target):
            return
        time.sleep(0.2)
    raise RuntimeError(f"launchd did not unload {target}; update stopped")


def verify(cli):
    version = output(cli, "--version").split()[-1]
    deadline = time.monotonic() + 40
    while True:
        status = subprocess.run([cli, "daemon", "status", "--json"], capture_output=True, text=True)
        if status.returncode == 0:
            info = json.loads(status.stdout)
            if not info["running"] or info["version"] != version:
                raise RuntimeError(f"expected daemon {version}; got {status.stdout}")
            if os.environ.get("CB_LIVE_OFFICE_WORD", "1") != "0":
                word = info["backends"].get("word", {})
                if not word.get("listening"):
                    raise RuntimeError(f"Word bridge is not listening: {word}")
            print(f"Verified daemon {version}, pid {info['pid']}.")
            return
        if time.monotonic() >= deadline:
            raise RuntimeError(f"daemon did not become ready: {status.stderr or status.stdout}")
        time.sleep(0.5)


def update(yes):
    if sys.platform != "darwin" or os.getuid() == 0:
        raise RuntimeError("Run as the logged-in macOS user, without sudo.")
    for command in ("uv", "npm", "launchctl", "pgrep"):
        if not shutil.which(command):
            raise RuntimeError(f"required command not found: {command}")
    domain = f"gui/{os.getuid()}"
    target = f"{domain}/{LABEL}"
    plist = Path.home() / "Library" / "LaunchAgents" / f"{LABEL}.plist"
    if plist.exists():
        with plist.open("rb") as f:
            env = plistlib.load(f).get("EnvironmentVariables", {})
        for key in ("CB_LIVE_OFFICE_RUNTIME_DIR", "CB_LIVE_OFFICE_CONFIG_DIR", "CB_LIVE_OFFICE_WORD_PORT",
                    "CB_LIVE_OFFICE_WORD", "CB_LIVE_OFFICE_WRITER"):
            if key in env:
                if os.environ.get(key, env[key]) != env[key]:
                    raise RuntimeError(f"{key} differs from the login item's value; use its environment to update.")
                os.environ[key] = env[key]
    for app in ("Microsoft Word", "soffice"):
        probe = subprocess.run(["pgrep", "-u", str(os.getuid()), "-x", app], stdout=subprocess.DEVNULL)
        if probe.returncode == 0:
            raise RuntimeError(f"Save your documents, quit {app}, then rerun the update.")
        if probe.returncode != 1:
            raise RuntimeError(f"could not check whether {app} is running")
    cli = Path(output("uv", "tool", "dir", "--bin")) / "cb-live-office"
    python = Path(output("uv", "tool", "dir")) / "cb-live-office-mcp-server/bin/python"
    print("Disconnect CB Live Office MCP clients before continuing. This will reinstall the tool and Writer helper.")
    if not yes and input("Continue [y/N]? ").strip().lower() not in ("y", "yes"):
        return
    subprocess.run(["npm", "ci", "--include=dev"], cwd=ROOT / "addin", check=True)
    subprocess.run(["npm", "run", "build"], cwd=ROOT / "addin", check=True)
    was_loaded = loaded(target)
    if was_loaded and not plist.is_file():
        raise RuntimeError(f"loaded job has no {plist}; refusing to unload it")
    try:
        if was_loaded:
            subprocess.run(["launchctl", "bootout", target], check=True)
            wait_unloaded(target)
        # Also stop a daemon started on demand by a shim, including on first uv tool install.
        stop_cli = [cli] if cli.is_file() else ["uv", "run", "--locked", "--no-dev", "cb-live-office"]
        subprocess.run([*stop_cli, "daemon", "stop"], cwd=ROOT, check=True)
        subprocess.run(["uv", "tool", "install", "--no-cache", "--reinstall", str(ROOT)], check=True)
        subprocess.run([cli, "setup", "--refresh-writer", *(["-y"] if yes else [])], check=True)
        if not loaded(target):
            if was_loaded:
                subprocess.run(["launchctl", "bootstrap", domain, plist], check=True)
            else:
                subprocess.run([python, "-I", "-c",
                                "from cb_live_office_mcp_server.ipc import runtime_paths; "
                                "from cb_live_office_mcp_server.shim import spawn_daemon; "
                                "spawn_daemon(runtime_paths())"], check=True)
        verify(cli)
    except (OSError, ValueError, RuntimeError, subprocess.CalledProcessError, KeyboardInterrupt):
        if was_loaded and not loaded(target):
            print(f"Restoring the previously loaded login item from {plist}.", file=sys.stderr)
            subprocess.run(["launchctl", "bootstrap", domain, plist], check=True)
        raise
    print("Reopen your editors and Word task panes, then reconnect your MCP clients.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("-y", "--yes", action="store_true", help="approve update and all standard setup prompts")
    try:
        update(parser.parse_args().yes)
    except (OSError, EOFError, ValueError, RuntimeError, subprocess.CalledProcessError) as exc:
        sys.exit(f"Update failed: {exc}")
