"""C7 inspection of the installed daemon and LibreOffice: the local-only boundary.

Inspects the running processes with lsof/ps (read-only; nothing is started,
stopped or changed):
- the daemon listens only on 127.0.0.1 and has no non-loopback connection,
- the daemon socket and the helper socket are 0600 in a 0700 dir of this user,
- soffice has no TCP listener and no UNO `--accept` (command line or profile),
- with --watch N: samples the daemon's sockets every second for N seconds
  while you let an agent work; any non-loopback peer fails,
- with --document PATH: the file's bytes and mtime are the same at the end.

Run (macOS, after `cb-live-office setup`, daemon running; LibreOffice and
Word optional):
    uv run python tests/manual/c7_boundary_live.py [--watch 60] [--document FILE]
Not collected by pytest.
"""

import argparse
import hashlib
import os
import re
import stat
import subprocess
import sys
import time
from pathlib import Path

from cb_live_office_mcp_server import word, writer
from cb_live_office_mcp_server.ipc import default_runtime_dir, runtime_paths

LOOPBACK = re.compile(r"^(127\.\d+\.\d+\.\d+|\[::1\]|localhost)$")
LO_PROFILE = Path.home() / "Library/Application Support/LibreOffice/4/user/registrymodifications.xcu"
results = []


def check(name, ok, detail=""):
    results.append(ok)
    print(f"{'PASS' if ok else 'FAIL'}  {name}{'  -- ' + str(detail) if detail else ''}", flush=True)


def run(*cmd):
    return subprocess.run(cmd, capture_output=True, text=True).stdout


def inet(pid):
    """(proto, local, remote or None, state) per TCP/UDP socket of pid."""
    rows = []
    for line in run("lsof", "-nP", "-a", "-p", str(pid), "-i").splitlines()[1:]:
        cols = line.split()
        proto, name = cols[7], " ".join(cols[8:])
        m = re.match(r"(\S+?)(?:->(\S+))?(?: \((\w+)\))?$", name)
        if m:
            rows.append((proto, m.group(1), m.group(2), m.group(3)))
    return rows


def host(endpoint):
    return endpoint.rsplit(":", 1)[0]


def private_socket(name, path):
    try:
        st, dst = os.stat(path), os.stat(path.parent)
    except FileNotFoundError:
        check(name, False, f"{path} missing")
        return
    ok = (stat.S_ISSOCK(st.st_mode) and stat.S_IMODE(st.st_mode) == 0o600 and st.st_uid == os.getuid()
          and stat.S_IMODE(dst.st_mode) == 0o700 and dst.st_uid == os.getuid())
    check(name, ok, f"{path} {oct(stat.S_IMODE(st.st_mode))}, dir {oct(stat.S_IMODE(dst.st_mode))}")


def daemon_pid(paths):
    for pid in run("lsof", "-t", str(paths.socket)).split():
        if "daemon run" in run("ps", "-o", "command=", "-p", pid):
            return int(pid)
    return None


def check_daemon(pid):
    rows = inet(pid)
    listen = [r for r in rows if r[3] == "LISTEN"]
    check("daemon listens only on 127.0.0.1", bool(listen) and all(host(r[1]) == "127.0.0.1" for r in listen),
          [r[1] for r in listen] or "no listener (Word bridge off?)")
    port = int(os.environ.get(word.ENV_WORD_PORT) or word.DEFAULT_PORT)
    check(f"Word bridge on 127.0.0.1:{port}", any(r[1] == f"127.0.0.1:{port}" for r in listen))
    remote = [r for r in rows if r[2] and not LOOPBACK.match(host(r[2]))]
    check("daemon has no non-loopback connection", not remote, remote)
    check("daemon has no UDP socket", not [r for r in rows if r[0] == "UDP"])


def check_libreoffice():
    pids = run("pgrep", "-x", "soffice").split()
    if not pids:
        print("SKIP  LibreOffice is not running")
        return
    for pid in pids:
        listen = [r for r in inet(pid) if r[3] == "LISTEN"]
        check(f"soffice {pid} has no TCP listener", not listen, listen)
        cmd = run("ps", "-o", "command=", "-p", pid)
        check(f"soffice {pid} runs without --accept", "accept" not in cmd, cmd.strip())
    xcu = LO_PROFILE.read_text(errors="replace") if LO_PROFILE.exists() else ""
    check("profile sets no UNO connection URL", "ooSetupConnectionURL" not in xcu, LO_PROFILE)
    helper = writer.helper_socket(runtime_paths(default_runtime_dir()))
    private_socket("helper socket is user-only", helper)
    owners = run("lsof", "-t", str(helper)).split()
    check("helper socket belongs to soffice", any(p in pids for p in owners), owners)


def watch(pid, seconds):
    print(f"watching the daemon's sockets for {seconds}s; let an agent read and edit now ...", flush=True)
    seen = set()
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        seen |= {r[2] for r in inet(pid) if r[2] and not LOOPBACK.match(host(r[2]))}
        time.sleep(1)
    check(f"no non-loopback peer during {seconds}s", not seen, sorted(seen))


def fingerprint(path):
    return hashlib.sha256(path.read_bytes()).hexdigest(), path.stat().st_mtime_ns


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--watch", type=int, default=0, help="seconds to sample the daemon's sockets")
    ap.add_argument("--document", type=Path, help="a saved document an agent edits meanwhile")
    args = ap.parse_args()
    if sys.platform != "darwin":
        print("macOS only")
        return 1
    before = fingerprint(args.document) if args.document else None

    paths = runtime_paths(default_runtime_dir())
    private_socket("daemon socket is user-only", paths.socket)
    pid = daemon_pid(paths)
    check("installed daemon is running", pid is not None, pid or "run `cb-live-office setup` or start an agent")
    if pid:
        check_daemon(pid)
    check_libreoffice()
    if pid and args.watch:
        watch(pid, args.watch)
    if args.document:
        input(f"  let the agent edit {args.document} (do not save), then press Enter ")
        check("document file unchanged on disk", fingerprint(args.document) == before, args.document)

    print(f"\n{sum(results)}/{len(results)} passed")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
