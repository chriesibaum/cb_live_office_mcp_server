"""Exercise update sequencing without changing the user's install or launchd jobs."""

import importlib.util
from pathlib import Path
import plistlib
import subprocess

import pytest


@pytest.fixture
def updater(tmp_path, monkeypatch):
    script = Path(__file__).resolve().parents[1] / "scripts/update-macos.py"
    spec = importlib.util.spec_from_file_location("update_macos", script)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    monkeypatch.setattr(module.sys, "platform", "darwin")
    monkeypatch.setattr(module.os, "getuid", lambda: 1000)
    monkeypatch.setattr(module.shutil, "which", lambda name: name)
    monkeypatch.setattr(Path, "home", lambda: tmp_path)
    plist = tmp_path / "Library/LaunchAgents" / f"{module.LABEL}.plist"
    plist.parent.mkdir(parents=True)
    plist.write_bytes(plistlib.dumps({}))
    (tmp_path / "cb-live-office").touch()
    monkeypatch.setattr(module, "output", lambda *args: str(tmp_path))
    return module


@pytest.mark.parametrize("fail_at", [None, "build", "install"])
def test_managed_update_order_and_recovery(updater, monkeypatch, fail_at):
    calls = []
    loaded = True
    monkeypatch.setattr(updater, "loaded", lambda target: loaded)

    def run(args, **kw):
        nonlocal loaded
        if args[0] == "pgrep":
            return subprocess.CompletedProcess(args, 1)
        action = ("build" if args[:2] == ["npm", "run"] else "install" if args[:2] == ["uv", "tool"]
                  else args[2] if args[1] == "daemon" else args[1])
        calls.append(action)
        if action == fail_at:
            raise subprocess.CalledProcessError(1, args)
        if action == "bootout":
            loaded = False
        if action in ("bootstrap", "setup"):
            loaded = True
        if action == "setup":
            assert "--refresh-writer" in args
        return subprocess.CompletedProcess(args, 0)

    monkeypatch.setattr(updater.subprocess, "run", run)
    monkeypatch.setattr(updater, "verify", lambda cli: calls.append("verify"))
    if fail_at:
        with pytest.raises(subprocess.CalledProcessError):
            updater.update(True)
    else:
        updater.update(True)
    expected = ["ci", "build", "bootout", "stop", "install", "setup", "verify"]
    if fail_at == "build":
        expected = expected[:2]
    elif fail_at == "install":
        expected = expected[:5] + ["bootstrap"]
    assert calls == expected and loaded
