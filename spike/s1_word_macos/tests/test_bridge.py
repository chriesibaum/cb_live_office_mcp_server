"""Bridge tests that run without Word: a fake pane stands in for the task pane."""

from __future__ import annotations

import asyncio
import json
import ssl
import subprocess
import urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest
from websockets.asyncio.client import connect
from websockets.exceptions import InvalidStatus

from s1spike import certs, manifest
from s1spike.__main__ import Control
from s1spike.server import BridgeError, BridgeServer


@pytest.fixture(scope="session")
def cert_paths(tmp_path_factory) -> certs.CertPaths:
    return certs.ensure_certs(tmp_path_factory.mktemp("certs"))


@pytest.fixture
def client_ssl(cert_paths) -> ssl.SSLContext:
    return ssl.create_default_context(cafile=str(cert_paths.ca_cert))


@pytest.fixture
async def server(cert_paths):
    srv = BridgeServer(certfile=cert_paths.cert, keyfile=cert_paths.key, port=0, call_timeout=1.0)
    await srv.start()
    yield srv
    await srv.close()


def pane_url(srv, token=None):
    return f"wss://localhost:{srv.port}/ws?role=pane&token={token or srv.token}"


async def fake_pane(srv, client_ssl, handler, **kw):
    """Connect like the task pane and answer calls with handler(method, params)."""
    ws = await connect(pane_url(srv), ssl=client_ssl, origin=srv.origin, **kw)
    await ws.send(json.dumps({"type": "hello", "info": {"version": "16.0-fake"}}))
    assert json.loads(await ws.recv()) == {"type": "welcome"}

    async def loop():
        async for raw in ws:
            msg = json.loads(raw)
            reply = await handler(msg["method"], msg["params"])
            await ws.send(json.dumps({"type": "response", "id": msg["id"], **reply}))

    task = asyncio.create_task(loop())
    await asyncio.wait_for(srv.pane_connected.wait(), 2)
    return ws, task


# ---- certificates & manifest ---------------------------------------------
def test_leaf_cert_has_localhost_sans_and_chains_to_ca(cert_paths):
    text = subprocess.run(["openssl", "x509", "-in", str(cert_paths.cert), "-noout", "-text"],
                          capture_output=True, text=True, check=True).stdout
    assert "DNS:localhost" in text and "IP Address:127.0.0.1" in text
    assert "TLS Web Server Authentication" in text
    subprocess.run(["openssl", "verify", "-CAfile", str(cert_paths.ca_cert), str(cert_paths.cert)], check=True,
                   capture_output=True)
    assert oct(cert_paths.key.stat().st_mode & 0o777) == "0o600"


def test_ensure_certs_is_idempotent(cert_paths):
    before = cert_paths.cert.read_bytes()
    assert certs.ensure_certs(cert_paths.dir).cert.read_bytes() == before


def test_manifest_is_valid_and_points_at_localhost(tmp_path):
    xml = manifest.render_manifest("https://localhost:47821")
    ns = {"o": "http://schemas.microsoft.com/office/appforoffice/1.1"}
    root = ET.fromstring(xml)
    assert root.find("o:Id", ns).text == manifest.ADDIN_ID
    assert root.find("o:DefaultSettings/o:SourceLocation", ns).get("DefaultValue") == "https://localhost:47821/taskpane.html"
    assert root.find("o:Hosts/o:Host", ns).get("Name") == "Document"
    target = manifest.sideload("https://localhost:47821", wef_dir=tmp_path / "wef")
    assert target.read_text() == xml


# ---- HTTPS static serving --------------------------------------------------
def fetch(srv, path, client_ssl):
    with urllib.request.urlopen(f"https://localhost:{srv.port}{path}", context=client_ssl) as r:
        return r.status, r.headers, r.read()


async def test_taskpane_page_embeds_token_and_wss_url(server, client_ssl):
    status, headers, body = await asyncio.to_thread(fetch, server, "/taskpane.html", client_ssl)
    page = body.decode()
    assert status == 200 and headers["Cache-Control"] == "no-store"
    assert json.dumps(server.token) in page and json.dumps(server.wss_url) in page
    assert "__TOKEN__" not in page


async def test_static_assets_and_traversal(server, client_ssl):
    status, headers, body = await asyncio.to_thread(fetch, server, "/assets/icon-32.png", client_ssl)
    assert headers["Content-Type"] == "image/png" and body.startswith(b"\x89PNG")
    status, headers, _ = await asyncio.to_thread(fetch, server, "/commands.js", client_ssl)
    assert headers["Content-Type"].startswith("text/javascript")
    with pytest.raises(urllib.error.HTTPError) as e:
        await asyncio.to_thread(fetch, server, "/../server.py", client_ssl)
    assert e.value.code == 404
    e.value.close()


async def test_listens_on_loopback_only(server):
    assert {addr[0] for addr in server.bound_addresses()} == {"127.0.0.1"}


# ---- websocket auth --------------------------------------------------------
@pytest.mark.parametrize("token", ["", "wrong"])
async def test_rejects_missing_or_bad_token(server, client_ssl, token):
    url = f"wss://localhost:{server.port}/ws?role=pane&token={token}"
    with pytest.raises(InvalidStatus) as e:
        await connect(url, ssl=client_ssl, origin=server.origin)
    assert e.value.response.status_code == 403


async def test_rejects_stale_token_after_restart(cert_paths, client_ssl):
    first = BridgeServer(certfile=cert_paths.cert, keyfile=cert_paths.key, port=0)
    await first.start()
    port, stale = first.port, first.token
    await first.close()
    second = BridgeServer(certfile=cert_paths.cert, keyfile=cert_paths.key, port=port)
    await second.start()
    try:
        assert second.token != stale
        with pytest.raises(InvalidStatus):
            await connect(pane_url(second, stale), ssl=client_ssl, origin=second.origin)
    finally:
        await second.close()


async def test_rejects_pane_from_foreign_origin(server, client_ssl):
    with pytest.raises(InvalidStatus) as e:
        await connect(pane_url(server), ssl=client_ssl, origin="https://evil.example")
    assert e.value.response.status_code == 403


async def test_pane_must_say_hello(server, client_ssl):
    ws = await connect(pane_url(server), ssl=client_ssl, origin=server.origin)
    await ws.send(json.dumps({"type": "nope"}))
    await ws.wait_closed()
    assert ws.close_code == 1008 and not server.pane_connected.is_set()


# ---- WSS message exchange ---------------------------------------------------
async def test_call_round_trip_through_control_client(server, client_ssl, cert_paths):
    seen = []

    async def handler(method, params):
        seen.append((method, params))
        return {"result": {"echo": params}}

    ws, task = await fake_pane(server, client_ssl, handler)
    async with Control(server.port, server.token, cert_paths.ca_cert) as c:
        assert (await c.call("server.status"))["panes"] == [{"version": "16.0-fake"}]
        assert await c.call("get_paragraphs", {"start": 1}) == {"echo": {"start": 1}}
    assert seen == [("get_paragraphs", {"start": 1})]
    task.cancel()
    await ws.close()


async def test_pane_errors_are_propagated(server, client_ssl):
    async def handler(method, params):
        return {"error": {"code": "TRACKING_OFF", "message": "off"}}

    ws, task = await fake_pane(server, client_ssl, handler)
    with pytest.raises(BridgeError) as e:
        await server.call("replace_text", {})
    assert e.value.code == "TRACKING_OFF"
    task.cancel()
    await ws.close()


async def test_no_pane_and_timeout_and_disconnect(server, client_ssl):
    with pytest.raises(BridgeError) as e:
        await server.call("info")
    assert e.value.code == "NO_EDITOR_CONNECTED"

    async def slow(method, params):
        await asyncio.sleep(5)
        return {"result": None}

    ws, task = await fake_pane(server, client_ssl, slow)
    with pytest.raises(BridgeError) as e:
        await server.call("info")
    assert e.value.code == "EDITOR_BUSY"

    pending = asyncio.create_task(server.call("info"))
    await asyncio.sleep(0.1)
    task.cancel()
    await ws.close()
    with pytest.raises(BridgeError) as e:
        await pending
    assert e.value.code == "NO_EDITOR_CONNECTED"
    assert not server.pane_connected.is_set()
