"""Daemon wire contract: one JSON object per line over the IPC socket.

Request:  {"id": int, "method": str, "params": {...}}
Response: {"id": int, "ok": true,  "result": <tool result>}
          {"id": int, "ok": false, "error": {"code", "message", "hint"?, "details"?}}

`error.code` is one of the §6 codes, or INVALID_REQUEST for malformed calls.

A session is bound to its connection: the shim sends `hello` once with
{"session": <uuid>, "name": <clientInfo.name or null>} before `list_tools`
or `call_tool` {"name", "arguments"}. `ping` and `sessions` need no hello.

Lifetime: a connection keeps the daemon alive once it sends `attach` (the
shim does so right after connecting) or `hello`. Control methods `ping`,
`status`, `sessions` and `stop` never do; `stop` answers, then the daemon
shuts down.
Requests on one connection may be answered out of order; match on `id`.
"""

from __future__ import annotations

import json
from typing import Any

from .errors import InvalidRequest, OfficeError

INVALID_REQUEST = "INVALID_REQUEST"
PROTOCOL_VERSION = 1


def to_wire(value: Any) -> Any:
    """Turn model objects (anything with to_dict) into JSON-compatible data."""
    if hasattr(value, "to_dict"):
        return value.to_dict()
    if isinstance(value, (list, tuple)):
        return [to_wire(v) for v in value]
    if isinstance(value, dict):
        return {k: to_wire(v) for k, v in value.items()}
    return value


def ok(request_id: int, result: Any) -> dict[str, Any]:
    return {"id": request_id, "ok": True, "result": to_wire(result)}


def fail(request_id: int, exc: OfficeError | InvalidRequest) -> dict[str, Any]:
    if isinstance(exc, OfficeError):
        error = exc.to_dict()
    else:
        error = {"code": INVALID_REQUEST, "message": str(exc)}
    return {"id": request_id, "ok": False, "error": error}


def encode(message: dict[str, Any]) -> bytes:
    return json.dumps(message, ensure_ascii=False, separators=(",", ":")).encode() + b"\n"


def result_of(response: dict[str, Any]) -> Any:
    """Client side: return the result or raise the structured error."""
    if response.get("ok"):
        return response.get("result")
    error = response["error"]
    if error["code"] == INVALID_REQUEST:
        raise InvalidRequest(error["message"])
    raise OfficeError.from_dict(error)
