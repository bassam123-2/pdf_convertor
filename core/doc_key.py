"""
A stable key for an open document, for the caches kept per document.

A document's id() is its address, and a document opened after another was
closed can get the same one: every scanned page rebuilt or flattened into a
document of its own does. A cache keyed by id() would then serve one page's
reading, fonts or words for another. Each document is given its own number
instead, kept on it.
"""
from __future__ import annotations

import itertools

_NEXT = itertools.count(1)


def document_key(document) -> int:
    stamp = getattr(document, "_pdf_tool_stamp", None)
    if stamp is None:
        stamp = next(_NEXT)
        try:
            setattr(document, "_pdf_tool_stamp", stamp)
        except Exception:
            return -id(document)
    return stamp
