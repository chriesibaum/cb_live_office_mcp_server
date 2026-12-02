"""Structured errors returned by every tool (spec §6, Errors)."""

from __future__ import annotations

from enum import StrEnum
from typing import Any


class ErrorCode(StrEnum):
    NO_EDITOR_CONNECTED = "NO_EDITOR_CONNECTED"
    TRACKING_OFF = "TRACKING_OFF"
    DOCUMENT_NOT_FOUND = "DOCUMENT_NOT_FOUND"
    CONFLICT_NOT_FOUND = "CONFLICT_NOT_FOUND"
    CONFLICT_CHANGED = "CONFLICT_CHANGED"
    AMBIGUOUS = "AMBIGUOUS"
    UNSUPPORTED = "UNSUPPORTED"
    EDITOR_BUSY = "EDITOR_BUSY"
    EDIT_OUTCOME_UNKNOWN = "EDIT_OUTCOME_UNKNOWN"
    EDIT_APPLIED_RESULT_UNAVAILABLE = "EDIT_APPLIED_RESULT_UNAVAILABLE"
    EDIT_PENDING = "EDIT_PENDING"


class OfficeError(Exception):
    """An expected, structured failure that is reported to the agent as data.

    `hint` tells the agent what to do next (re-read, ask the user to turn on
    tracking, open the task pane, ...). `details` carries machine-readable
    context such as the paragraph index whose hash no longer matches.
    """

    def __init__(
        self,
        code: ErrorCode,
        message: str,
        *,
        hint: str | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(f"{code}: {message}")
        self.code = ErrorCode(code)
        self.message = message
        self.hint = hint
        self.details = dict(details or {})

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"code": str(self.code), "message": self.message}
        if self.hint:
            out["hint"] = self.hint
        if self.details:
            out["details"] = self.details
        return out

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> OfficeError:
        return cls(
            ErrorCode(data["code"]),
            data["message"],
            hint=data.get("hint"),
            details=data.get("details"),
        )


class InvalidRequest(ValueError):
    """A malformed call (bad target shape, missing field).

    Not one of the §6 codes: it is a caller bug, not a document state, so the
    MCP layer reports it as invalid parameters rather than as an OfficeError.
    """
