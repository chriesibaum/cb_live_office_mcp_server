"""Local CA + localhost leaf certificate via the system `openssl` binary.

Word for Mac renders the task pane in a WKWebView, which uses the macOS
trust store. We therefore create a private CA (trusted once, in the user's
login keychain) and a leaf certificate for localhost / 127.0.0.1 signed by it.
"""

from __future__ import annotations

import os
import subprocess
from dataclasses import dataclass
from pathlib import Path

CA_SUBJECT = "/CN=cb-live-office S1 spike local CA"
LEAF_SUBJECT = "/CN=localhost"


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

    def exist(self) -> bool:
        return all(p.exists() for p in (self.ca_key, self.ca_cert, self.key, self.cert))


def _openssl(*args: str, cwd: Path) -> None:
    subprocess.run(["openssl", *args], cwd=cwd, check=True, capture_output=True)


def ensure_certs(directory: Path, *, force: bool = False) -> CertPaths:
    paths = CertPaths(directory)
    if paths.exist() and not force:
        return paths
    directory.mkdir(parents=True, exist_ok=True)
    os.chmod(directory, 0o700)

    _openssl("genrsa", "-out", str(paths.ca_key), "2048", cwd=directory)
    _openssl(
        "req", "-x509", "-new", "-key", str(paths.ca_key), "-sha256", "-days", "825",
        "-subj", CA_SUBJECT,
        "-addext", "basicConstraints=critical,CA:TRUE",
        "-addext", "keyUsage=critical,keyCertSign,cRLSign",
        "-addext", "subjectKeyIdentifier=hash",
        "-out", str(paths.ca_cert),
        cwd=directory,
    )
    _openssl("genrsa", "-out", str(paths.key), "2048", cwd=directory)
    csr = directory / "localhost.csr"
    _openssl("req", "-new", "-key", str(paths.key), "-subj", LEAF_SUBJECT, "-out", str(csr), cwd=directory)
    ext = directory / "leaf.ext"
    ext.write_text(
        "basicConstraints=CA:FALSE\n"
        "keyUsage=critical,digitalSignature,keyEncipherment\n"
        "extendedKeyUsage=serverAuth\n"
        "subjectAltName=DNS:localhost,IP:127.0.0.1\n"
        "subjectKeyIdentifier=hash\n"
        "authorityKeyIdentifier=keyid,issuer\n"
    )
    # Apple requires leaf certs to be valid for <= 825 days.
    _openssl(
        "x509", "-req", "-in", str(csr), "-CA", str(paths.ca_cert), "-CAkey", str(paths.ca_key),
        "-CAcreateserial", "-days", "397", "-sha256", "-extfile", str(ext), "-out", str(paths.cert),
        cwd=directory,
    )
    csr.unlink(missing_ok=True)
    ext.unlink(missing_ok=True)
    for p in (paths.ca_key, paths.key):
        os.chmod(p, 0o600)
    return paths


def trust_command(paths: CertPaths) -> list[str]:
    """Command that trusts the CA for the current user (macOS asks for the login password)."""
    keychain = Path.home() / "Library/Keychains/login.keychain-db"
    return ["security", "add-trusted-cert", "-r", "trustRoot", "-k", str(keychain), str(paths.ca_cert)]


def is_trusted(paths: CertPaths) -> bool:
    res = subprocess.run(
        ["security", "verify-cert", "-c", str(paths.cert), "-p", "ssl", "-s", "localhost"],
        capture_output=True,
    )
    return res.returncode == 0
