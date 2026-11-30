"""Target resolution and conflict checks (spec §5 rules 1, 2 and 6, D35, D36).

Pure functions over a snapshot of paragraphs, so every backend can run them
inside its own transaction and they can be unit-tested without an editor.
"""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass

from .errors import ErrorCode, OfficeError
from .model import Para, ParagraphRangeTarget, ParagraphTarget, TextTarget

_REREAD = "Re-read the paragraph and retry with its current hash."


def check_tracking(document: str, track: bool, tracking_on: bool) -> None:
    """Rule 6: `track=True` needs the user's tracking switch on. Never toggles it.

    `track=False` allows an untracked edit; if tracking is on anyway, the
    editor records the edit as a revision and the switch stays as it is.
    """
    if track and not tracking_on:
        raise OfficeError(
            ErrorCode.TRACKING_OFF,
            "track changes is off in this document",  # `document` is the editor's key, not the agent's id
            hint="Ask the user to turn on track changes, or to allow an untracked edit "
            "(retry with track=false).",
        )


def locate_paragraph(paras: Sequence[Para], target: ParagraphTarget) -> int | None:
    """The index `target` still refers to, or None (D36).

    A stable id is only a locator: it wins only if that paragraph still has
    the expected hash. Otherwise index + hash decides. After Enter at the end
    of the target, its id names the new paragraph, whose hash differs, so the
    index finds the original.
    """
    if target.id is not None:
        for p in paras:
            if p.id == target.id and p.hash == target.expect_hash:
                return p.index
    if 0 <= target.paragraph < len(paras) and paras[target.paragraph].hash == target.expect_hash:
        return target.paragraph
    return None


def paragraph_changed(target: ParagraphTarget, current_hash: str | None) -> OfficeError:
    return OfficeError(
        ErrorCode.CONFLICT_CHANGED,
        f"paragraph {target.paragraph} changed since it was read",
        hint=_REREAD,
        details={
            "paragraph": target.paragraph,
            "expect_hash": target.expect_hash,
            "current_hash": current_hash,
        },
    )


def check_paragraph(paras: Sequence[Para], target: ParagraphTarget) -> int:
    """Return the index of the paragraph `target` still refers to, else CONFLICT_CHANGED."""
    index = locate_paragraph(paras, target)
    if index is not None:
        return index
    current = paras[target.paragraph].hash if 0 <= target.paragraph < len(paras) else None
    raise paragraph_changed(target, current)


def changed_in_range(paras: Sequence[Para], target: ParagraphRangeTarget) -> list[int]:
    """Indices in the range whose hash differs from the expected one (or that no longer exist)."""
    return [
        i
        for i in range(target.start, target.end + 1)
        if i >= len(paras) or paras[i].hash != target.expect_hashes.get(i)
    ]


def range_changed(changed: Sequence[int]) -> OfficeError:
    return OfficeError(
        ErrorCode.CONFLICT_CHANGED,
        f"paragraphs {list(changed)} changed since they were read",
        hint="Re-read the range and retry with current hashes.",
        details={"changed": list(changed)},
    )


def check_paragraph_range(paras: Sequence[Para], target: ParagraphRangeTarget) -> range:
    """Validate every hash in the range; one mismatch rejects the whole range."""
    changed = changed_in_range(paras, target)
    if changed:
        raise range_changed(changed)
    return range(target.start, target.end + 1)


def check_target(paras: Sequence[Para], target: ParagraphTarget | ParagraphRangeTarget) -> range:
    """Paragraph or range target -> the paragraphs it names now, else CONFLICT_CHANGED."""
    if isinstance(target, ParagraphTarget):
        index = check_paragraph(paras, target)
        return range(index, index + 1)
    return check_paragraph_range(paras, target)


@dataclass(frozen=True, slots=True)
class TextMatch:
    paragraph: int
    start: int  # offset into the paragraph's visible text
    end: int  # exclusive


def find_text(paras: Sequence[Para], text: str, within_paragraph: int | None = None) -> list[TextMatch]:
    """Every exact match of `text` in document order, overlapping ones included.

    Matches never span paragraphs. Overlaps count, so "aa" in "aaa" is two
    matches and therefore ambiguous rather than silently the first one.
    """
    if not text:
        return []
    out: list[TextMatch] = []
    for p in paras:
        if within_paragraph is not None and p.index != within_paragraph:
            continue
        pos = p.text.find(text)
        while pos != -1:
            out.append(TextMatch(p.index, pos, pos + len(text)))
            pos = p.text.find(text, pos + 1)
    return out


def resolve_text(paras: Sequence[Para], target: TextTarget) -> TextMatch:
    """Resolve a text target against the live visible text; exactly one match or an error."""
    return select_match(find_text(paras, target.text, target.within_paragraph), target)


def select_match(matches: Sequence[TextMatch], target: TextTarget) -> TextMatch:
    """Pick the one match `target` names from all its matches in document order, else raise.

    Live editors run `find_text`'s rules inside their own transaction and,
    when they cannot pick exactly one match, send all matches back without
    writing. The daemon then calls this, so the errors are the same for every
    editor.
    """
    scope = "" if target.within_paragraph is None else f" in paragraph {target.within_paragraph}"
    if target.occurrence is not None:
        if target.occurrence <= len(matches):
            return matches[target.occurrence - 1]
        raise OfficeError(
            ErrorCode.CONFLICT_NOT_FOUND,
            f"occurrence {target.occurrence} of {target.text!r} not found{scope}"
            f" ({len(matches)} found)",
            hint="Re-read the document and retry with the current text.",
            details={"text": target.text, "occurrence": target.occurrence, "found": len(matches)},
        )
    if not matches:
        raise OfficeError(
            ErrorCode.CONFLICT_NOT_FOUND,
            f"{target.text!r} not found{scope}",
            hint="Re-read the document and retry with the current text. Matches never span paragraphs.",
            details={"text": target.text},
        )
    if len(matches) > 1:
        raise OfficeError(
            ErrorCode.AMBIGUOUS,
            f"{target.text!r} occurs {len(matches)} times{scope}",
            hint="Quote more surrounding text, or pass occurrence (1-based, document order) or within_paragraph.",
            details={"text": target.text, "paragraphs": [m.paragraph for m in matches]},
        )
    return matches[0]
