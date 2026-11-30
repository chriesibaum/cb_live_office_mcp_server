"""Localhost TLS certificate for the Word bridge (spec §8; S1).

Office add-ins must be served over HTTPS. Word for Mac renders the task pane
in a WKWebView that uses the macOS trust store, so we create a private CA
(trusted once by the user) and a `localhost`/`127.0.0.1` leaf signed by it,
with the system `openssl`. The leaf needs subject and authority key ids, or
strict verifiers (Python 3.14) reject it (S1).

The daemon creates the files on first start if they are missing; trusting
the CA is done by `cb-live-office setup` (`setup.py`), with the user's consent.
"""

from __future__ import annotations

import os
import subprocess
import sys
from dataclasses import dataclass
from datetime import date
from pathlib import Path

ENV_CONFIG_DIR = "CB_LIVE_OFFICE_CONFIG_DIR"
# The CA's common name gets its creation date, so a replaced CA can be told
# apart from its successor in Keychain Access.
CA_NAME = "cb-live-office local CA"
LEAF_SUBJECT = "/CN=localhost"


def config_dir() -> Path:
    """Per-user state: `$CB_LIVE_OFFICE_CONFIG_DIR`, else the platform's config location."""
    if override := os.environ.get(ENV_CONFIG_DIR):
        return Path(override)
    if sys.platform == "darwin":
        return Path.home() / "Library/Application Support/cb-live-office"
    base = os.environ.get("XDG_CONFIG_HOME") or str(Path.home() / ".config")
    return Path(base) / "cb-live-office"


@dataclass(frozen=True)
class CertPaths:
    dir: Path

    @property
    def ca_key(self) -> Path:
        return self.dir / "ca.key"

    @property
    def ca_cert(self) -> Path:
        return self.dir / "ca.pem"

    @property
    def key(self) -> Path:
        return self.dir / "localhost.key"

    @property
    def cert(self) -> Path:
        return self.dir / "localhost.pem"

    def replaced_cas(self) -> list[Path]:
        """Old CA certificates kept until setup has removed them from the trust store."""
        return sorted(self.dir.glob("ca-replaced-*.pem"))

    def exist(self) -> bool:
        return all(p.exists() for p in (self.ca_key, self.ca_cert, self.key, self.cert))


def default_cert_paths() -> CertPaths:
    return CertPaths(config_dir() / "certs")


class CertificateError(RuntimeError):
    pass


def _openssl(*args: str, cwd: Path) -> None:
    try:
        subprocess.run(["openssl", *args], cwd=cwd, check=True, capture_output=True)
    except FileNotFoundError:
        raise CertificateError("openssl not found; it is needed to create the localhost certificate") from None
    except subprocess.CalledProcessError as exc:
        raise CertificateError(f"openssl {args[0]} failed: {exc.stderr.decode(errors='replace').strip()}") from None


def ensure_certs(paths: CertPaths, *, force: bool = False) -> CertPaths:
    """Create the CA and leaf if missing (or `force`). Keys are 0600, the directory 0700.

    A missing leaf alone is re-signed by the existing CA, so a trusted CA stays trusted.
    """
    if paths.exist() and not force:
        return paths
    directory = paths.dir
    directory.mkdir(parents=True, exist_ok=True)
    os.chmod(directory, 0o700)
    old = os.umask(0o077)
    try:
        if force or not (paths.ca_key.exists() and paths.ca_cert.exists()):
            _make_ca(paths)
        _make_leaf(paths)
    finally:
        os.umask(old)
    return paths


def replace_ca(paths: CertPaths) -> CertPaths:
    """New CA and leaf; the old CA is kept as `ca-replaced-<sha1>.pem` until it is untrusted."""
    if paths.ca_cert.exists():
        paths.ca_cert.rename(paths.dir / f"ca-replaced-{sha1(paths.ca_cert)}.pem")
    return ensure_certs(paths, force=True)


def sha1(cert: Path) -> str:
    """SHA-1 fingerprint in upper-case hex, as `security` prints it."""
    res = subprocess.run(["openssl", "x509", "-noout", "-fingerprint", "-sha1", "-in", str(cert)],
                         capture_output=True, text=True)
    if res.returncode != 0:
        raise CertificateError(f"cannot read {cert}: {res.stderr.strip()}")
    return res.stdout.strip().split("=", 1)[1].replace(":", "")


def common_name(cert: Path) -> str:
    res = subprocess.run(["openssl", "x509", "-noout", "-subject", "-nameopt", "multiline", "-in", str(cert)],
                         capture_output=True, text=True)
    for line in res.stdout.splitlines():
        key, _, value = line.strip().partition("=")
        if key.strip() == "commonName":
            return value.strip()
    return CA_NAME


def renew_leaf(paths: CertPaths) -> CertPaths:
    """Re-sign the localhost leaf with the existing CA (no new trust needed)."""
    paths.key.unlink(missing_ok=True)
    paths.cert.unlink(missing_ok=True)
    return ensure_certs(paths)


def valid_for(cert: Path, seconds: int) -> bool:
    """Whether the certificate file is still valid `seconds` from now."""
    try:
        res = subprocess.run(
            ["openssl", "x509", "-checkend", str(seconds), "-noout", "-in", str(cert)],
            capture_output=True,
        )
    except FileNotFoundError:
        raise CertificateError("openssl not found; it is needed to check the localhost certificate") from None
    return res.returncode == 0


def _make_ca(paths: CertPaths) -> None:
    directory = paths.dir
    _openssl("genrsa", "-out", str(paths.ca_key), "2048", cwd=directory)
    _openssl(
        "req", "-x509", "-new", "-key", str(paths.ca_key), "-sha256", "-days", "825",
        "-subj", f"/CN={CA_NAME} ({date.today().isoformat()})",
        "-addext", "basicConstraints=critical,CA:TRUE",
        "-addext", "keyUsage=critical,keyCertSign,cRLSign",
        "-addext", "subjectKeyIdentifier=hash",
        "-out", str(paths.ca_cert),
        cwd=directory,
    )


def _make_leaf(paths: CertPaths) -> None:
    directory = paths.dir
    _openssl("genrsa", "-out", str(paths.key), "2048", cwd=directory)
    csr = directory / "localhost.csr"
    ext = directory / "leaf.ext"
    _openssl("req", "-new", "-key", str(paths.key), "-subj", LEAF_SUBJECT, "-out", str(csr), cwd=directory)
    ext.write_text(
        "basicConstraints=CA:FALSE\n"
        "keyUsage=critical,digitalSignature,keyEncipherment\n"
        "extendedKeyUsage=serverAuth\n"
        "subjectAltName=DNS:localhost,IP:127.0.0.1\n"
        "subjectKeyIdentifier=hash\n"
        "authorityKeyIdentifier=keyid,issuer\n"
    )
    try:
        # Apple accepts leaf certificates valid for at most 825 days.
        _openssl(
            "x509", "-req", "-in", str(csr), "-CA", str(paths.ca_cert), "-CAkey", str(paths.ca_key),
            "-CAcreateserial", "-days", "397", "-sha256", "-extfile", str(ext), "-out", str(paths.cert),
            cwd=directory,
        )
    finally:
        csr.unlink(missing_ok=True)
        ext.unlink(missing_ok=True)


def trust_command(paths: CertPaths) -> list[str]:
    """macOS: trust the CA for the current user (asks for the login password once)."""
    keychain = Path.home() / "Library/Keychains/login.keychain-db"
    return ["security", "add-trusted-cert", "-r", "trustRoot", "-k", str(keychain), str(paths.ca_cert)]


def untrust_commands(ca_cert: Path, fingerprint: str) -> list[list[str]]:
    """macOS: drop the CA's trust setting, then the certificate itself, from the login keychain."""
    keychain = str(Path.home() / "Library/Keychains/login.keychain-db")
    return [
        ["security", "remove-trusted-cert", str(ca_cert)],
        ["security", "delete-certificate", "-Z", fingerprint, keychain],
    ]


def in_keychain_command(name: str) -> list[str]:
    """macOS: lists the SHA-1 of every login-keychain certificate whose name contains `name`."""
    keychain = str(Path.home() / "Library/Keychains/login.keychain-db")
    return ["security", "find-certificate", "-a", "-c", name, "-Z", keychain]


def verify_command(paths: CertPaths) -> list[str]:
    """macOS: exits 0 if the system trusts the leaf for TLS to localhost."""
    return ["security", "verify-cert", "-c", str(paths.cert), "-p", "ssl", "-s", "localhost"]

