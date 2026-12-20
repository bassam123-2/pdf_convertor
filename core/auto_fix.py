# -*- coding: utf-8 -*-
"""
Mend the faults the text check finds, where the page picture settles them.

The check (core.text_verify) holds Word's text against a reading of each
page picture. A difference alone does not say which side is right: the
PDF's font can be broken, or the picture reader can take one letter for
another. A fault is mended here only when the evidence settles it:

- A number Word has turned around (2202 for 2022) is turned back when the
  picture, read again enlarged, shows the same digits.
- A word is replaced when the picture, read again enlarged, gives the same
  word, the reader was sure of it, and Word's spelling is a broken one (a
  glyph no Arabic word has) or a spelling the picture shows nowhere else
  while the picture's word is printed elsewhere in the document.

Word's spelling must stand once in the whole file, so the one place is
changed and nothing else. Every change is listed, with its spot on the
page, so it can be checked at a glance. The rest stays on the review list.
"""

from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass

import fitz

from core import text_verify

SURE = 93.0  # how sure the first reading must be of a word
_TEXT = re.compile(r"(<w:t(?:\s[^>]*)?>)([^<]*)(</w:t>)")
_PARTS = re.compile(r"word/(document|header\d*|footer\d*)\.xml$")
_LETTER = r"[\w\u0600-\u06FF]"


@dataclass
class Fix:
    page: int
    box: tuple[float, float, float, float]
    before: str
    after: str
    kind: str  # "number", "word" or "glyph" (a broken spelling)


def _second_look(page: fitz.Page, box) -> list[str]:
    """The words in one spot of the page, read again cut out and enlarged."""
    try:
        from core import paddle_ocr
    except Exception:
        return []
    rect = fitz.Rect(box)
    pad = max(2.0, rect.height * 0.4)
    clip = fitz.Rect(rect.x0 - pad, rect.y0 - pad, rect.x1 + pad, rect.y1 + pad) & page.rect
    if clip.is_empty:
        return []
    try:
        png = page.get_pixmap(matrix=fitz.Matrix(5.0, 5.0), clip=clip, alpha=False).tobytes("png")
        found = paddle_ocr.read_either(png) or []
    except Exception:
        return []
    return [word.text for word in found]


_DOTLESS = "\u066e\u066f\u06a1\u06ba"  # ٮ ٯ ڡ ں: letters a broken font leaves without their dots


def _broken(word: str) -> bool:
    """A spelling no Arabic word has: dotless or presentation-form letters, private-use or Latin among Arabic."""
    if any(char in _DOTLESS or 0xE000 <= ord(char) <= 0xF8FF or 0xFB50 <= ord(char) <= 0xFEFF for char in word):
        return True
    return bool(re.search(r"[\u0600-\u06FF]", word) and re.search(r"[A-Za-z\u1100-\u18FF]", word))


_DOTTED = {"\u066e": "بتثني", "\u066f": "ق", "\u06a1": "فق", "\u06ba": "ن", "ى": "يى"}


def _dottings(word: str, most: int = 200) -> list[str]:
    """The words a dotless spelling can be, its dots put back every way."""
    import itertools

    choices = [_DOTTED.get(char, char) for char in word]
    if any(0xFB50 <= ord(char) <= 0xFEFF or 0xE000 <= ord(char) <= 0xF8FF for char in word):
        return []
    count = 1
    for choice in choices:
        count *= len(choice)
    if count > most:
        return []
    return ["".join(parts) for parts in itertools.product(*choices)]


def _skeleton(word: str) -> str:
    return text_verify._skeleton(text_verify._fold(word)) if hasattr(text_verify, "_skeleton") else text_verify._fold(word)


def _close(one: str, other: str, least: float) -> bool:
    import difflib

    one, other = text_verify._fold(one), text_verify._fold(other)
    return bool(one and other) and abs(len(one) - len(other)) <= 2 and difflib.SequenceMatcher(None, one, other).ratio() >= least


def _turned_back(written: str, seen_digits: str) -> str:
    """Word's number in the order the picture shows, in Word's own digits."""
    flipped = written[::-1]
    if text_verify._digits_only(flipped.translate(text_verify._DIGITS)) == seen_digits:
        return flipped
    parts = re.split(r"([/\-.:,،])", written)
    values, marks = parts[0::2], parts[1::2]
    if len(values) >= 2:
        values.reverse()
        joined = values[0] + "".join(mark + value for mark, value in zip(marks, values[1:]))
        if text_verify._digits_only(joined.translate(text_verify._DIGITS)) == seen_digits:
            return joined
    return ""


def plan(document: fitz.Document, verdicts, everything: str) -> list[Fix]:
    """The faults the picture settles. `everything` is all of Word's text."""
    fixes: list[Fix] = []
    folded_all: dict[str, int] = {}
    for raw in everything.split():
        key = text_verify._fold(raw)
        if key:
            folded_all[key] = folded_all.get(key, 0) + 1
    for verdict in verdicts:
        for item in verdict.mismatches:
            if not item.written or not 1 <= item.page <= document.page_count:
                continue
            page = document[item.page - 1]
            if item.kind == "reversed_number":
                seen = [text_verify._digits_only(v) for v in text_verify._numbers(item.seen)]
                seen = max(seen, key=len) if seen else ""
                again = "".join(
                    text_verify._digits_only(v) for text in _second_look(page, item.box) for v in text_verify._numbers(text)
                )
                if len(seen) < 2 or seen not in again:
                    continue
                after = _turned_back(item.written, seen)
                if after and after != item.written:
                    fixes.append(Fix(item.page, item.box, item.written, after, "number"))
            elif item.kind == "word":
                seen = item.seen.strip("()[]{}.,:;،؛\"'«»")
                if _broken(item.written):
                    # Letters without their dots: the document's own word of
                    # the same letter shapes, when there is one and the
                    # picture's reading is close to it.
                    shape = _skeleton(item.written)
                    same = {raw.strip("()[]{}.,:;،؛\"'«»") for raw in everything.split()}
                    same = {word for word in same if word and not _broken(word) and _skeleton(word) == shape}
                    if len(same) == 1:
                        word = same.pop()
                        if _close(word, seen, 0.7):
                            fixes.append(Fix(item.page, item.box, item.written, word, "glyph"))
                        continue
                    # Or the dots from the picture: of the ways to dot the
                    # PDF's letters, the one a reading of the picture spells.
                    readings = {text_verify._fold(seen)} | {
                        text_verify._fold(part) for text in _second_look(page, item.box) for part in text.split()
                    }
                    dotted = [word for word in _dottings(item.written) if text_verify._fold(word) in readings]
                    if len(dotted) == 1:
                        fixes.append(Fix(item.page, item.box, item.written, dotted[0], "glyph"))
                    continue
                if item.score < SURE or not _close(seen, item.written, 0.6):
                    continue
                again = {text_verify._fold(part) for text in _second_look(page, item.box) for part in text.split()}
                if text_verify._fold(seen) not in again:
                    continue
                printed_elsewhere = folded_all.get(text_verify._fold(seen), 0) >= 1
                if printed_elsewhere and folded_all.get(text_verify._fold(item.written), 0) <= 1:
                    fixes.append(Fix(item.page, item.box, item.written, seen, "word"))
    return fixes


def apply(docx_bytes: bytes, fixes: list[Fix]) -> tuple[bytes, list[Fix]]:
    """Make the changes in the Word file. Returns the file and the changes made."""
    if not fixes:
        return docx_bytes, []
    source = zipfile.ZipFile(io.BytesIO(docx_bytes))
    parts = {name: source.read(name).decode("utf-8") for name in source.namelist() if _PARTS.search(name)}
    done: list[Fix] = []
    for fix in fixes:
        pattern = re.compile(rf"(?<!{_LETTER}){re.escape(fix.before)}(?!{_LETTER})")
        hits = [(name, match) for name, xml in parts.items() for t in _TEXT.finditer(xml) for match in pattern.finditer(t.group(2))]
        # A broken spelling is never right, wherever it stands; any other
        # spelling is changed only in its one place.
        if not hits or (len(hits) != 1 and fix.kind != "glyph"):
            continue  # it stands in more places, or is split across runs: left for review
        name = hits[0][0]

        def swap(match, fix=fix, pattern=pattern):
            return match.group(1) + pattern.sub(fix.after, match.group(2)) + match.group(3)

        parts[name] = _TEXT.sub(swap, parts[name])
        done.append(fix)
    if not done:
        return docx_bytes, []
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = parts[info.filename].encode("utf-8") if info.filename in parts else source.read(info.filename)
            target.writestr(info, data)
    return out.getvalue(), done


def settled(verdicts, done: list[Fix]) -> None:
    """Take the mended faults off the review list."""
    keys = {(fix.page, fix.before) for fix in done}
    for verdict in verdicts:
        kept = []
        for item in verdict.mismatches:
            if (item.page, item.written) in keys:
                verdict.agreed += 1
            else:
                kept.append(item)
        verdict.mismatches = kept
