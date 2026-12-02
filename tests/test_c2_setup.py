"""C2 · `cb-live-office setup`, Word on macOS.

Runs against a fake home (Word container, wef folder) with stubbed trust
commands; certificates are created with the real openssl. The last tests
run the real macOS commands read-only (no keychain changes).
"""

import io
import plistlib
import subprocess
import sys
from pathlib import Path

import pytest

from cb_live_office_mcp_server import certs, cli, manifest, setup

URL = "https://localhost:47830"


class FakeMac(setup.MacSystem):
    def __init__(self, home: Path, *, word=True, container=True, trusted=False, trust_ok=True,
                 trust_sticks=True, running=False):
        super().__init__(home=home)
        self.app = home / "Applications/Microsoft Word.app" if word else None
        if self.app:
            (self.app / "Contents").mkdir(parents=True)
            with open(self.app / "Contents/Info.plist", "wb") as f:
                plistlib.dump({"CFBundleShortVersionString": "16.115.2"}, f)
        if container:
            (self.container / "Data/Documents").mkdir(parents=True)
        self.trusted, self.trust_ok, self.trust_sticks, self.running = trusted, trust_ok, trust_sticks, running
        self.trust_calls = 0
        self.untrust_ok = True
        self.untrusted: list[str] = []

    def find_word(self):
        return self.app

    def word_running(self):
        return self.running

    def is_trusted(self, paths):
        return self.trusted

    def untrust(self, ca_cert):
        self.untrusted.append(certs.sha1(ca_cert))
        return self.untrust_ok

    def trust(self, paths):
        self.trust_calls += 1
        self.trusted = self.trust_ok and self.trust_sticks
        return self.trust_ok


@pytest.fixture
def env(tmp_path):
    class Env:
        cert_paths = certs.CertPaths(tmp_path / "config/certs")
        config = tmp_path / "config"
        out = io.StringIO()
        questions: list[str] = []
        answer = True

        def mac(self, **kw):
            return FakeMac(tmp_path / "home", **kw)

        def run(self, system):
            def ask(q):
                self.questions.append(q)
                return self.answer
            return setup.setup_word_macos(base_url=URL, system=system, cert_paths=self.cert_paths,
                                          config_dir=self.config, ask=ask, out=self.out)

    return Env()


def test_fresh_install_trusts_and_sideloads(env):
    mac = env.mac()
    assert env.run(mac) is True
    assert env.cert_paths.exist() and mac.trust_calls == 1 and len(env.questions) == 1
    target = mac.wef_dir / manifest.MANIFEST_NAME
    assert target.read_text() == manifest.render_manifest(URL)
    assert (env.config / manifest.MANIFEST_NAME).read_text() == target.read_text()
    out = env.out.getvalue()
    assert "all local users are trusted" in out
    assert "(created)" in out and "16.115.2" in out and "trusted:     yes" in out
    assert "Start Word" in out and "Developer Add-ins" in out


def test_rerun_asks_nothing_and_keeps_certificate(env):
    env.run(env.mac())
    ca = env.cert_paths.ca_cert.read_bytes()
    env.questions.clear()
    mac = FakeMac(env.config.parent / "home2", trusted=True)
    assert env.run(mac) is True
    assert env.questions == [] and mac.trust_calls == 0
    assert env.cert_paths.ca_cert.read_bytes() == ca
    assert "(created)" not in env.out.getvalue().split("Word\n")[-1]


def test_word_running_asks_for_restart(env):
    env.run(env.mac(trusted=True, running=True))
    assert "Quit and restart Word" in env.out.getvalue()


def test_word_missing_is_skipped(env):
    assert env.run(env.mac(word=False)) is False
    assert "not found" in env.out.getvalue() and not env.cert_paths.exist()


@pytest.mark.parametrize("kw, answer, message", [
    ({}, False, "declined"),
    ({"trust_ok": False}, True, "cancelled or denied"),
    ({"trust_sticks": False}, True, "still does not trust"),
])
def test_trust_failure_gives_manual_steps(env, kw, answer, message):
    env.answer = answer
    mac = env.mac(**kw)
    with pytest.raises(setup.SetupFailed) as failed:
        env.run(mac)
    text = failed.value.render()
    assert message in text and "Keychain Access" in text and str(env.cert_paths.ca_cert) in text
    assert f'"{certs.common_name(env.cert_paths.ca_cert)}"' in text
    assert "security add-trusted-cert" in text
    assert not (mac.wef_dir / manifest.MANIFEST_NAME).exists()


def test_word_never_started_gives_manual_steps(env):
    with pytest.raises(setup.SetupFailed) as failed:
        env.run(env.mac(trusted=True, container=False))
    assert "Start Word once" in failed.value.render()


def test_blocked_wef_folder_gives_manual_steps(env):
    mac = env.mac(trusted=True)
    documents = mac.container / "Data/Documents"
    documents.chmod(0o500)
    try:
        with pytest.raises(setup.SetupFailed) as failed:
            env.run(mac)
    finally:
        documents.chmod(0o700)
    text = failed.value.render()
    assert "could not sideload" in text and "⇧⌘G" in text and "App Management" in text
    assert str(env.config / manifest.MANIFEST_NAME) in text
    assert (env.config / manifest.MANIFEST_NAME).exists()


def test_missing_openssl_gives_manual_steps(env, monkeypatch):
    monkeypatch.setenv("PATH", "")
    with pytest.raises(setup.SetupFailed) as failed:
        env.run(env.mac())
    assert "openssl not found" in failed.value.render()


def test_expiring_leaf_is_renewed_with_same_ca(env, monkeypatch):
    certs.ensure_certs(env.cert_paths)
    ca, leaf = env.cert_paths.ca_cert.read_bytes(), env.cert_paths.cert.read_bytes()
    real = certs.valid_for
    monkeypatch.setattr(certs, "valid_for", lambda c, s: False if c == env.cert_paths.cert else real(c, s))
    env.run(env.mac(trusted=True))
    assert env.cert_paths.ca_cert.read_bytes() == ca and env.cert_paths.cert.read_bytes() != leaf
    assert "(renewed)" in env.out.getvalue() and "daemon stop" in env.out.getvalue()


@pytest.fixture
def expiring_ca(env, monkeypatch):
    certs.ensure_certs(env.cert_paths)
    old = certs.sha1(env.cert_paths.ca_cert)
    monkeypatch.setattr(certs, "valid_for", lambda c, s, real=certs.valid_for:
                        False if certs.sha1(c) == old else real(c, s))
    return old


def test_expiring_ca_is_replaced_and_the_old_one_removed(env, expiring_ca):
    mac = env.mac()
    env.run(mac)
    assert certs.sha1(env.cert_paths.ca_cert) != expiring_ca and mac.trust_calls == 1
    assert mac.untrusted == [expiring_ca] and env.cert_paths.replaced_cas() == []
    assert '(CA expired, recreated)' in env.out.getvalue() and "old CA:" in env.out.getvalue()


def test_old_ca_stays_until_the_new_one_is_trusted(env, expiring_ca):
    env.answer = False
    mac = env.mac()
    with pytest.raises(setup.SetupFailed):
        env.run(mac)
    assert mac.untrusted == [] and len(env.cert_paths.replaced_cas()) == 1
    env.answer = True
    env.run(mac)
    assert mac.untrusted == [expiring_ca] and env.cert_paths.replaced_cas() == []


def test_failed_removal_warns_and_retries(env, expiring_ca):
    mac = env.mac()
    mac.untrust_ok = False
    env.run(mac)
    out = env.out.getvalue()
    assert "warning: could not remove the replaced CA" in out and f"-Z {expiring_ca}" in out
    assert len(env.cert_paths.replaced_cas()) == 1
    mac.untrust_ok = True
    env.run(mac)
    assert env.cert_paths.replaced_cas() == []


def test_ca_name_carries_its_creation_date(env):
    import datetime

    certs.ensure_certs(env.cert_paths)
    assert certs.common_name(env.cert_paths.ca_cert) == \
        f"{certs.CA_NAME} ({datetime.date.today().isoformat()})"


def test_ask_tty_without_terminal_is_no(monkeypatch):
    monkeypatch.setattr(sys, "stdin", io.StringIO("y\n"))
    assert setup.ask_tty("trust?") is False


# --- CLI ----------------------------------------------------------------------


@pytest.fixture
def cli_mac(tmp_path, monkeypatch):
    holder = {}

    def factory():
        holder["mac"] = FakeMac(tmp_path / "home", **holder.get("kw", {}))
        return holder["mac"]

    monkeypatch.setattr(sys, "platform", "darwin")
    monkeypatch.setattr(setup, "MacSystem", factory)
    monkeypatch.setattr(setup, "setup_libreoffice_macos", lambda **kw: False)  # C3 has its own tests
    return holder


def test_cli_setup_yes_succeeds(cli_mac, capsys):
    assert cli.main(["setup", "--yes"]) == 0
    out = capsys.readouterr().out
    assert cli_mac["mac"].trust_calls == 1 and "add-in:" in out


def test_cli_setup_without_terminal_fails_with_steps(cli_mac, capsys, monkeypatch):
    monkeypatch.setattr(sys, "stdin", io.StringIO(""))
    assert cli.main(["setup"]) == 1
    err = capsys.readouterr().err
    assert "error: certificate trust declined" in err and "Manual steps:" in err


def test_cli_setup_other_platforms_not_yet(monkeypatch, capsys):
    monkeypatch.setattr(sys, "platform", "win32")
    assert cli.main(["setup"]) == 2
    assert "backlog C2/C3" in capsys.readouterr().err


# --- real macOS commands, read-only -----------------------------------------

mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="macOS only")


@mac_only
def test_real_verify_rejects_an_untrusted_fresh_ca(tmp_path):
    paths = certs.ensure_certs(certs.CertPaths(tmp_path / "certs"))
    assert setup.MacSystem().is_trusted(paths) is False


@mac_only
def test_real_word_lookup(tmp_path):
    mac = setup.MacSystem()
    app = mac.find_word()
    if app is None:
        pytest.skip("Word not installed")
    assert app.name.endswith(".app") and mac.word_version(app)
    assert isinstance(mac.word_running(), bool)


def test_real_validity_check(tmp_path):
    paths = certs.ensure_certs(certs.CertPaths(tmp_path / "certs"))
    assert certs.valid_for(paths.cert, 3600) and not certs.valid_for(paths.cert, 400 * 24 * 3600)
    assert subprocess.run(["openssl", "version"], capture_output=True).returncode == 0


@mac_only
def test_real_untrust_of_an_unknown_ca_is_a_harmless_no_op(tmp_path):
    paths = certs.ensure_certs(certs.CertPaths(tmp_path / "certs"))
    before = subprocess.run(certs.in_keychain_command(certs.CA_NAME), capture_output=True, text=True).stdout
    assert setup.MacSystem().untrust(paths.ca_cert) is True
    after = subprocess.run(certs.in_keychain_command(certs.CA_NAME), capture_output=True, text=True).stdout
    assert before == after
