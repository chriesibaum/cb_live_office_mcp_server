"""Outline, heading sections, search and selection context (spec §6 Read, B1).

Pure functions over one snapshot of the body (`Para` list from a single
editor read), so both editors share them and they test without an editor.
A heading is a paragraph with outline level 1-9 (`Para.level`, reported by
the editor). Its section runs up to the next heading of the same or a
higher level (a lower number), or to the end of the body.
"""

from __future__ import annotations

import re
from collections.abc import Sequence
from typing import Any

from .addressing import find_text
from .errors import ErrorCode, InvalidRequest, OfficeError
from .model import Para, Selection

FIND_CONTEXT = 40  # characters of context on each side of a match, within its paragraph
SELECTION_CONTEXT = 80


def section_end(paras: Sequence[Para], heading: int) -> int:
    """End (exclusive) of the section under heading `heading`."""
    level = paras[heading].level
    for p in paras[heading + 1 :]:
        if p.level and p.level <= level:
            return p.index
    return len(paras)


def outline(paras: Sequence[Para]) -> list[dict[str, Any]]:
    """Every heading in document order with level, index, hash and section end (exclusive)."""
    return [
        {"index": p.index, "level": p.level, "text": p.text, "hash": p.hash, "end": section_end(paras, p.index)}
        for p in paras
        if p.level
    ]


def heading_path(paras: Sequence[Para], index: int) -> list[Para]:
    """The headings enclosing paragraph `index`, outermost first (a heading includes itself)."""
    path: list[Para] = []
    for p in paras[: index + 1]:
        if p.level:
            while path and path[-1].level >= p.level:
                path.pop()
            path.append(p)
    return path


def _brief(p: Para) -> dict[str, Any]:
    return {"index": p.index, "level": p.level, "text": p.text}


def resolve_heading(paras: Sequence[Para], heading: int | str) -> int:
    """The heading a `read(heading=...)` names: a paragraph index or the exact heading text."""
    if isinstance(heading, int):
        if 0 <= heading < len(paras) and paras[heading].level:
            return heading
        if 0 <= heading < len(paras):
            message = f"paragraph {heading} is not a heading now"
        else:
            message = f"there is no paragraph {heading}: the body has {len(paras)}"
        raise OfficeError(
            ErrorCode.CONFLICT_CHANGED,
            message,
            hint="Call get_outline again for the current heading indices.",
            details={"heading": heading},
        )
    matches = [p for p in paras if p.level and p.text == heading]
    if not matches:
        # Headings the user may have meant: same text up to case and outer spaces.
        loose = heading.strip().casefold()
        near = [_brief(p) for p in paras if p.level and p.text.strip().casefold() == loose]
        raise OfficeError(
            ErrorCode.CONFLICT_NOT_FOUND,
            f"no heading {heading!r}",
            hint="Call get_outline for the current headings; match the heading text exactly, or pass its index.",
            details={"heading": heading, "similar": near},
        )
    if len(matches) > 1:
        raise OfficeError(
            ErrorCode.AMBIGUOUS,
            f"{len(matches)} headings read {heading!r}",
            hint="Pass the heading's paragraph index instead (see get_outline).",
            details={"heading": heading, "candidates": [_brief(p) for p in matches]},
        )
    return matches[0].index


def _matches(paras: Sequence[Para], query: str, ignore_case: bool) -> list[tuple[int, int, int]]:
    if not ignore_case:
        return [(m.paragraph, m.start, m.end) for m in find_text(paras, query)]
    # Regex keeps the offsets of the original text (lower() can change lengths).
    pattern = re.compile(re.escape(query), re.IGNORECASE)
    out = []
    for p in paras:
        m = pattern.search(p.text)
        while m:
            out.append((p.index, m.start(), m.end()))
            m = pattern.search(p.text, m.start() + 1)
    return out


def find(
    paras: Sequence[Para], query: str, *, ignore_case: bool = False, limit: int = 50
) -> dict[str, Any]:
    """Matches in document order, overlapping ones included, like replace_text counts them.

    Each match carries `occurrence`: its 1-based number among the exact
    matches of the matched text, so `replace_text(old=match, occurrence=n)`
    names the same place while the document is unchanged.
    """
    if not query:
        raise InvalidRequest("'query' must be a non-empty string")
    if any(c in query for c in "\n\r "):
        raise InvalidRequest("'query' must not contain paragraph breaks: matches never span paragraphs")
    hits = _matches(paras, query, ignore_case)
    occurrences: dict[str, list[tuple[int, int]]] = {}
    out = []
    for index, start, end in hits[:limit]:
        p = paras[index]
        text = p.text[start:end]
        if text not in occurrences:
            occurrences[text] = [(m.paragraph, m.start) for m in find_text(paras, text)]
        path = heading_path(paras, index)
        out.append(
            {
                "paragraph": index,
                "hash": p.hash,
                "start": start,
                "end": end,
                "text": text,
                "occurrence": occurrences[text].index((index, start)) + 1,
                "before": p.text[max(0, start - FIND_CONTEXT) : start],
                "after": p.text[end : end + FIND_CONTEXT],
                "heading": _brief(path[-1]) if path else None,
            }
        )
    return {"query": query, "total": len(hits), "truncated": len(hits) > limit, "matches": out}


def selection_context(sel: Selection, paras: Sequence[Para]) -> dict[str, Any]:
    """`get_selection`'s answer: the selection plus where it is and what surrounds it.

    `sel.paragraphs` come from the selection's own editor call; `paras` is a
    body read for headings and neighbours (it may be a moment newer).
    """
    first = sel.paragraphs[0] if sel.paragraphs else None
    last = sel.paragraphs[-1] if sel.paragraphs else None
    path = heading_path(paras, sel.start_paragraph) if sel.start_paragraph < len(paras) else []
    neighbours = {
        "previous": _para_brief(paras, sel.start_paragraph - 1),
        "next": _para_brief(paras, sel.end_paragraph + 1),
    }
    return sel.to_dict() | {
        "before": first.text[max(0, sel.start_offset - SELECTION_CONTEXT) : sel.start_offset] if first else "",
        "after": last.text[sel.end_offset : sel.end_offset + SELECTION_CONTEXT] if last else "",
        "paragraphs": [p.to_dict() for p in sel.paragraphs],
        "headings": [_brief(p) for p in path],
        **neighbours,
    }


def _para_brief(paras: Sequence[Para], index: int) -> dict[str, Any] | None:
    if 0 <= index < len(paras):
        p = paras[index]
        return {"index": p.index, "hash": p.hash, "text": p.text}
    return None


# --- the editors' selection answer -----------------------------------------------------
#
# The Word pane and the Writer helper answer `get_selection` with one of
#   {"status": "ok", "start_paragraph", "end_paragraph", "before", "after",
#    "paragraphs": [{index, text, style, level, id?}, ...]}   start..end, visible text
#   {"status": "outside", "reason": str}     no text selection in the body
# `before` is the visible text of the first paragraph before the selection,
# `after` that of the last paragraph after it. Offsets are derived here from
# strings, so they are Python positions whatever unit the editor counts in.

OUTSIDE_HINT = "Ask the user to put the cursor or select text in the document body (not a table, header or comment)."


def selection_outcome(raw: Any) -> Selection:
    if not isinstance(raw, dict):
        raise ValueError(f"bad get_selection answer: {raw!r}")
    status = raw.get("status")
    if status == "outside":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"no text selection in the document body: {raw.get('reason') or 'unknown reason'}",
            hint=OUTSIDE_HINT,
        )
    if status != "ok":
        raise ValueError(f"bad get_selection status {status!r}")
    start, end = int(raw["start_paragraph"]), int(raw["end_paragraph"])
    paras = [
        Para.make(int(p["index"]), p["text"], p.get("style") or "", p.get("id") or None, p.get("level"))
        for p in raw["paragraphs"]
    ]
    if end < start or [p.index for p in paras] != list(range(start, end + 1)):
        raise ValueError(f"get_selection paragraphs do not cover {start}..{end}")
    before, after = raw.get("before") or "", raw.get("after") or ""
    if not paras[0].text.startswith(before) or not paras[-1].text.endswith(after):
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            "the editor reported a selection that does not fit the visible text",
            hint="Ask the user to select the text again, away from tracked deletions.",
        )
    s, e = len(before), len(paras[-1].text) - len(after)
    # A selection ending at the very start of a paragraph (a whole paragraph
    # selected with its mark) ends at the end of the one before.
    if end > start and e == 0:
        paras.pop()
        end -= 1
        e = len(paras[-1].text)
    if start == end and e < s:
        raise OfficeError(ErrorCode.UNSUPPORTED, "the editor reported an inverted selection", hint=OUTSIDE_HINT)
    if start == end:
        text = paras[0].text[s:e]
    else:
        text = "\n".join([paras[0].text[s:], *(p.text for p in paras[1:-1]), paras[-1].text[:e]])
    return Selection(text, start, end, s, e, tuple(paras))
