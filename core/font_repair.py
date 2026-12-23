# -*- coding: utf-8 -*-
"""
Read the true letters of a PDF font whose Unicode map is wrong, by shape.

Some PDF writers (macOS Quartz among them) embed a subset of an Arabic font
and store a wrong Unicode value for many of its glyphs: a reader gets
"المناPضة" or "ب|ن" for المناقضة and بين. The glyph drawings themselves are
untouched. A subset glyph is an exact copy of the glyph in the full font, so
when the full font is installed (Sakkal Majalla, Arial, Times New Roman,
Traditional Arabic ... ship with Windows), each embedded glyph can be found
in it by its outline, and the full font says which letter it is:

    embedded glyph 26  --outline-->  installed glyph "lam.medi"
                       --cmap/GSUB-->  ل

No OCR, no guessing, and the text keeps its exact position, size, weight and
colour, because it is still the PDF's own text layer.

A font is only rewritten when its stored values disagree with the shapes:
a healthy font is left exactly as it was.
"""

from __future__ import annotations

from core.doc_key import document_key

import io
import logging
import os
import re
import sys

# Many installed fonts carry a few spare bytes in their "post" table; fontTools
# reports each one ("2 extra bytes in post.stringData array"). Harmless.
logging.getLogger("fontTools.ttLib.tables._p_o_s_t").setLevel(logging.ERROR)
from dataclasses import dataclass, field
from pathlib import Path

import fitz

_ARABIC = re.compile(r"[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]")
# Share of a font's glyphs whose stored letter must differ from its shape
# before the font is treated as broken.
BROKEN_SHARE = 0.2


# --------------------------------------------------------------------------
# Glyph outlines


def _outline_keys(font) -> dict[str, tuple]:
    """Glyph name -> a key made of its advance and its drawn outline."""
    from fontTools.pens.recordingPen import DecomposingRecordingPen

    glyphs = font.getGlyphSet()
    metrics = font["hmtx"].metrics if "hmtx" in font else {}
    units = float(font["head"].unitsPerEm or 1000)
    keys: dict[str, tuple] = {}
    for name in font.getGlyphOrder():
        try:
            pen = DecomposingRecordingPen(glyphs)
            glyphs[name].draw(pen)
        except Exception:
            continue
        if not pen.value:
            continue  # an empty glyph (space) says nothing about its letter
        scale = 1000.0 / units
        ops = tuple(
            (op, tuple((round(x * scale), round(y * scale)) for x, y in points))
            for op, points in pen.value
        )
        advance = round(metrics.get(name, (0, 0))[0] * scale)
        keys[name] = (advance, ops)
    return keys


def _glyph_text(font) -> dict[str, str]:
    """
    Glyph name -> the letters it draws, from the cmap and the GSUB features.

    A positional form (beh.init) is reached from its letter by a single
    substitution, a ligature (lam_alef) from its letters by a ligature
    substitution. Following those rules backwards gives every form its text.
    """
    text: dict[str, str] = {}
    try:
        cmap = font.getBestCmap() or {}
    except Exception:
        cmap = {}
    for code, name in sorted(cmap.items()):
        char = chr(code)
        # Presentation forms fold to their letter; a base letter wins.
        folded = _fold(char)
        if name not in text or (len(text[name]) == 1 and not _ARABIC.match(text[name])):
            text[name] = folded
        elif "\uFB50" <= text[name] <= "\uFEFF":
            text[name] = folded
    if "GSUB" not in font:
        return text
    lookups = []
    try:
        for lookup in font["GSUB"].table.LookupList.Lookup:
            for sub in lookup.SubTable:
                while getattr(sub, "LookupType", None) == 7 or type(sub).__name__ == "ExtensionSubst":
                    sub = sub.ExtSubTable
                lookups.append(sub)
    except Exception:
        return text
    for _round in range(6):
        changed = False
        for sub in lookups:
            kind = type(sub).__name__
            if kind == "SingleSubst":
                for source, target in (sub.mapping or {}).items():
                    if source in text and target not in text:
                        text[target] = text[source]
                        changed = True
            elif kind == "MultipleSubst":
                # One glyph drawn as several: the first carries the letter.
                for source, targets in (getattr(sub, "mapping", None) or {}).items():
                    if source in text and targets:
                        if targets[0] not in text:
                            text[targets[0]] = text[source]
                            changed = True
                        for extra in targets[1:]:
                            if extra not in text:
                                text[extra] = ""
                                changed = True
            elif kind == "AlternateSubst":
                for source, targets in (getattr(sub, "alternates", None) or {}).items():
                    for target in targets:
                        if source in text and target not in text:
                            text[target] = text[source]
                            changed = True
            elif kind == "LigatureSubst":
                for first, ligatures in (sub.ligatures or {}).items():
                    for ligature in ligatures:
                        parts = [first, *ligature.Component]
                        if ligature.LigGlyph not in text and all(part in text for part in parts):
                            text[ligature.LigGlyph] = "".join(text[part] for part in parts)
                            changed = True
        if not changed:
            break
    for name in _kashida_glyphs(font, text):
        text[name] = KASHIDA
    return text


# A justification stretch: a bar Word puts between joined letters to fill a
# line. It is no letter, so a repaired line leaves it out.
KASHIDA = "\x00kashida"


def _kashida_glyphs(font, text: dict[str, str]) -> list[str]:
    """Glyphs with no letter that are a bar on the tatweel's band (a stretch)."""
    from fontTools.pens.recordingPen import DecomposingRecordingPen

    try:
        cmap = font.getBestCmap() or {}
        tatweel = cmap.get(0x0640)
        if not tatweel:
            return []
        glyphs = font.getGlyphSet()

        def band(name):
            pen = DecomposingRecordingPen(glyphs)
            glyphs[name].draw(pen)
            points = [point for _op, args in pen.value for point in args]
            if len(pen.value) != 5 or len(points) != 4:
                return None
            ys = sorted({round(y) for _x, y in points})
            return tuple(ys) if len(ys) == 2 else None

        target = band(tatweel)
        if target is None:
            return []
        return [name for name in font.getGlyphOrder() if name not in text and name != tatweel and band(name) == target]
    except Exception:
        return []


# One glyph draws both the Persian and the Arabic yeh and kaf; an Arabic
# document means the Arabic letters.
# Persian forms of Arabic letters. The Persian yeh has no dots when it stands
# alone or ends a word, so there it is the Arabic alef maksura, and only its
# joining forms (initial and medial) are the dotted yeh.
_ARABIC_FORMS = {"\u06CC": "\u0649", "\u06A9": "\u0643", "\u06BE": "\u0647"}
# Alef maksura's own joining forms (FBE8, FBE9) are written for Uighur; in
# Arabic a yeh that joins on to the next letter is the dotted ي ("ريال").
_JOINING_YEH = {"\uFBFE", "\uFBFF", "\uFBE8", "\uFBE9"}


_YEH_JOINING_ON = re.compile("[\u06CC\u0649](?=[\u0620-\u064A\u066E-\u06D3])")


def _arabic_letters(text: str) -> str:
    """
    Arabic letters for Persian ones. A yeh with a letter after it in the
    same word joins on to it, so it is the dotted ي; only a yeh that ends
    the word is ى. The Rial sign ﷼ unfolds to ریال, which is ريال.
    """
    # One glyph serves the hyphen and the soft hyphen; drawn, it is a hyphen.
    text = text.replace("\u00AD", "-")
    return "".join(_ARABIC_FORMS.get(char, char) for char in _YEH_JOINING_ON.sub("\u064A", text))


def _fold(char: str) -> str:
    import unicodedata

    if char in _JOINING_YEH:
        return "\u064A"
    if "\uFB50" <= char <= "\uFDFF" or "\uFE70" <= char <= "\uFEFF":
        folded = unicodedata.normalize("NFKC", char)
        return _arabic_letters(folded) or char
    return _ARABIC_FORMS.get(char, char)


def _core_arabic(text: str) -> bool:
    return all("\u0621" <= char <= "\u064A" for char in text)


def _settle(options: set[str]) -> str | None:
    """
    The letters for a shape that several characters share, or None.

    One option is the answer. When a font draws a letter and its Persian or
    Urdu twin alike (ي and ی, ك and ک, ه and ە), the letter of the Arabic
    alphabet is taken. Any other clash is left alone: the shape cannot tell.
    """
    if len(options) == 1:
        return next(iter(options))
    core = [option for option in options if _core_arabic(option)]
    if len(core) == 1:
        return core[0]
    return None


# --------------------------------------------------------------------------
# Installed fonts


@dataclass
class _Reference:
    path: str
    index: int
    keys: dict[tuple, str] = field(default_factory=dict)  # outline key -> text


_REFERENCES: dict[tuple[str, int], _Reference | None] = {}
_FAMILY_FILES: dict[str, list[tuple[str, int]]] | None = None


def _font_dirs() -> list[Path]:
    dirs = []
    if sys.platform.startswith("win"):
        dirs.append(Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts")
        local = os.environ.get("LOCALAPPDATA", "")
        if local:
            dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    elif sys.platform == "darwin":
        dirs += [Path("/System/Library/Fonts"), Path("/Library/Fonts"), Path.home() / "Library" / "Fonts"]
    else:
        dirs += [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts",
                 Path.home() / ".local" / "share" / "fonts"]
    extra = os.environ.get("PDF_TOOL_FONT_DIRS", "")
    dirs += [Path(part) for part in extra.split(os.pathsep) if part]
    return [d for d in dirs if d.is_dir()]


def _key_name(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", name.lower())


def _family_files() -> dict[str, list[tuple[str, int]]]:
    """Compact family/PostScript name -> installed font files (path, index)."""
    global _FAMILY_FILES
    if _FAMILY_FILES is not None:
        return _FAMILY_FILES
    from fontTools.ttLib import TTCollection, TTFont

    found: dict[str, list[tuple[str, int]]] = {}
    for folder in _font_dirs():
        for path in folder.rglob("*"):
            if path.suffix.lower() not in {".ttf", ".otf", ".ttc", ".otc"}:
                continue
            try:
                if path.suffix.lower() in {".ttc", ".otc"}:
                    fonts = list(TTCollection(str(path), lazy=True).fonts)
                else:
                    fonts = [TTFont(str(path), lazy=True, fontNumber=0)]
            except Exception:
                continue
            for index, font in enumerate(fonts):
                try:
                    names = font["name"]
                    labels = {names.getDebugName(1) or "", names.getDebugName(4) or "",
                              names.getDebugName(6) or "", names.getDebugName(16) or ""}
                except Exception:
                    continue
                for label in labels:
                    if label:
                        found.setdefault(_key_name(label), []).append((str(path), index))
    _FAMILY_FILES = found
    return found


def _candidates(pdf_name: str) -> list[tuple[str, int]]:
    """Installed files that may hold the full font of an embedded subset."""
    base = re.sub(r"^[A-Z]{6}\+", "", pdf_name or "")
    files = _family_files()
    keys = [_key_name(base)]
    family = re.split(r"[-,]", base, maxsplit=1)[0]
    keys.append(_key_name(re.sub(r"(PSMT|MT|PS)$", "", family)))
    keys.append(_key_name(re.sub(r"(?<=[a-z])(?=[A-Z])", " ", re.sub(r"(PSMT|MT|PS)$", "", family))))
    seen, out = set(), []
    # Exact PostScript name first (it carries the weight), then the family.
    for key in keys:
        for item in files.get(key, []):
            if item not in seen:
                seen.add(item)
                out.append(item)
    return out


def _reference(path: str, index: int) -> _Reference | None:
    marker = (path, index)
    if marker in _REFERENCES:
        return _REFERENCES[marker]
    from fontTools.ttLib import TTFont

    try:
        font = TTFont(path, fontNumber=index)
        keys = _outline_keys(font)
        texts = _glyph_text(font)
    except Exception:
        _REFERENCES[marker] = None
        return None
    reference = _Reference(path, index)
    choices: dict[tuple, set[str]] = {}
    for name, key in keys.items():
        letters = texts.get(name)
        if letters:
            choices.setdefault(key, set()).add(letters)
    for key, options in choices.items():
        chosen = _settle(options)
        if chosen:
            reference.keys[key] = chosen
    _REFERENCES[marker] = reference
    return reference


def _structure(key: tuple) -> tuple:
    return (key[0], tuple((op, len(points)) for op, points in key[1]))


def _near_match(reference: _Reference, key: tuple) -> str | None:
    """
    The letters of the one reference glyph drawn almost exactly like `key`.

    Another release of a font can move a few points of a glyph slightly.
    A glyph with the same advance and the same drawing steps whose points
    lie within a small distance is taken, but only when it is clearly the
    closest: a second candidate nearly as close leaves the glyph unread.
    """
    groups = reference.__dict__.setdefault("_by_structure", None)
    if groups is None:
        groups = {}
        for candidate, letters in reference.keys.items():
            groups.setdefault(_structure(candidate), []).append((candidate, letters))
        reference.__dict__["_by_structure"] = groups
    options = groups.get(_structure(key), [])
    if not options:
        return None

    def distance(other: tuple) -> int:
        worst = 0
        for (_op, a), (_op2, b) in zip(key[1], other[1]):
            for (x1, y1), (x2, y2) in zip(a, b):
                worst = max(worst, abs(x1 - x2) + abs(y1 - y2))
        return worst

    ranked = sorted(((distance(candidate), letters) for candidate, letters in options), key=lambda item: item[0])
    best, letters = ranked[0]
    if best > 30:
        return None
    if len(ranked) > 1 and ranked[1][0] <= best * 2 + 4 and ranked[1][1] != letters:
        return None
    return letters


# --------------------------------------------------------------------------
# Embedded fonts


@dataclass
class EmbeddedMap:
    """Letters of one embedded font, by glyph id, read from shapes."""

    name: str
    letters: dict[int, str]
    advances: dict[int, float]
    units: float
    matched: int
    reference: str


_EMBEDDED: dict[tuple, EmbeddedMap | None] = {}
_BY_CONTENT: dict[tuple, EmbeddedMap | None] = {}


def embedded_map(document: fitz.Document, xref: int, pdf_name: str) -> EmbeddedMap | None:
    """Glyph id -> letters for one embedded TrueType/OpenType font, or None."""
    marker = (document_key(document), getattr(document, "name", ""), xref)
    if marker in _EMBEDDED:
        return _EMBEDDED[marker]
    _EMBEDDED[marker] = None
    try:
        _name, ext, _kind, data = document.extract_font(xref)
    except Exception:
        return None
    if not data or ext not in {"ttf", "otf", "cff", "ttc"}:
        return None
    # The same font file in another document (each rebuilt scan page is its
    # own document with the same face) is matched once.
    import hashlib

    content = (hashlib.sha1(data).hexdigest(), pdf_name)
    if content in _BY_CONTENT:
        _EMBEDDED[marker] = _BY_CONTENT[content]
        return _BY_CONTENT[content]
    from fontTools.ttLib import TTFont

    try:
        font = TTFont(io.BytesIO(data))
        keys = _outline_keys(font)
        order = font.getGlyphOrder()
        units = float(font["head"].unitsPerEm or 1000)
        metrics = font["hmtx"].metrics if "hmtx" in font else {}
    except Exception:
        return None
    best: EmbeddedMap | None = None
    candidates = list(_candidates(pdf_name))
    # A PDF may name a font one way while the font file carries another name:
    # Word 2013 writes "Arabic Transparent,Bold" for glyphs that are Arial
    # Bold's. The file's own PostScript and full names find it too.
    try:
        own = [font["name"].getDebugName(number) or "" for number in (6, 4, 1)]
    except Exception:
        own = []
    for name in own:
        for item in _candidates(name) if name else []:
            if item not in candidates:
                candidates.append(item)
    for path, index in candidates:
        reference = _reference(path, index)
        if reference is None:
            continue
        letters: dict[int, str] = {}
        for gid, name in enumerate(order):
            key = keys.get(name)
            if key is not None and key in reference.keys:
                letters[gid] = reference.keys[key]
            elif key is not None:
                near = _near_match(reference, key)
                if near:
                    letters[gid] = near
                else:
                    # The subset kept the glyph's standard name (uni0649 for
                    # the alef maksura): the name says which letter it is.
                    named = re.fullmatch(r"uni([0-9A-F]{4})", name or "")
                    if named and _ARABIC.match(chr(int(named.group(1), 16))):
                        letters[gid] = _fold(chr(int(named.group(1), 16)))
            elif key is None and gid and float(metrics.get(name, (0, 0))[0]) > units * 0.1:
                # Nothing drawn but the pen moves on: a space.
                letters[gid] = " "
        drawn = sum(1 for name in order if name in keys)
        if drawn and len(letters) >= max(3, drawn * 0.6) and (best is None or len(letters) > best.matched):
            advances = {gid: float(metrics.get(name, (0, 0))[0]) for gid, name in enumerate(order)}
            letters = {gid: _arabic_letters(text) for gid, text in letters.items()}
            best = EmbeddedMap(pdf_name, letters, advances, units, len(letters), path)
    _EMBEDDED[marker] = best
    if len(_BY_CONTENT) > 64:
        _BY_CONTENT.clear()
    _BY_CONTENT[content] = best
    return best


# --------------------------------------------------------------------------
# Pages


def _base(name: str) -> str:
    return re.sub(r"^[A-Z]{6}\+", "", name or "")


_PAGE_MAPS: dict[tuple, dict[str, list[EmbeddedMap]]] = {}


def page_maps(page: fitz.Page) -> dict[str, list[EmbeddedMap]]:
    """Compact font name (see _key_name) -> shape maps of its subsets on this page."""
    marker = (document_key(page.parent), getattr(page.parent, "name", ""), page.number)
    if marker in _PAGE_MAPS:
        return _PAGE_MAPS[marker]
    maps: dict[str, list[EmbeddedMap]] = {}
    try:
        fonts = page.get_fonts(full=True)
    except Exception:
        fonts = []
    for entry in fonts:
        xref, ext, _kind, basefont = int(entry[0]), entry[1], entry[2], str(entry[3] or "")
        if ext not in {"ttf", "otf", "cff"}:
            continue
        found = embedded_map(page.parent, xref, basefont)
        if found is not None:
            maps.setdefault(_key_name(_base(basefont)), []).append(found)
    if len(_PAGE_MAPS) > 64:
        _PAGE_MAPS.clear()
    _PAGE_MAPS[marker] = maps
    return maps


def _pick(maps: list[EmbeddedMap], trace: dict) -> EmbeddedMap | None:
    """
    The subset a trace was drawn with.

    A page may hold several subsets of one font under the same name, each
    with its own glyph numbers. The glyph widths the trace drew are compared
    with each subset's advances; the subset that agrees wins.
    """
    if len(maps) == 1:
        return maps[0]
    size = float(trace.get("size") or 0) or 1.0
    best, best_error = None, None
    for candidate in maps:
        error = 0.0
        counted = 0
        for raw in trace.get("chars") or []:
            gid = int(raw[1])
            if gid < 0:
                continue
            box = raw[3]
            drawn = float(box[2]) - float(box[0])
            expected = candidate.advances.get(gid)
            if expected is None:
                error += size
                counted += 1
                continue
            error += abs(drawn - expected * size / candidate.units)
            counted += 1
        if counted and (best_error is None or error < best_error):
            best, best_error = candidate, error
    return best


_GARBAGE = re.compile(r"[\x00-\x1f\ufffd\ue000-\uf8ff\u0370-\u03ff\u1400-\u167f\u0180-\u024f]")


def _garbage(char: str) -> bool:
    """A stored value that is plainly not the glyph's letter."""
    return bool(_GARBAGE.match(char))


def _agreement(candidate: EmbeddedMap, trace: dict) -> tuple[int, int]:
    """How many glyphs of a trace store the letter their shape draws, of those known."""
    agree = known = 0
    for raw in trace.get("chars") or []:
        gid = int(raw[1])
        if gid < 0:
            continue
        letters = candidate.letters.get(gid)
        if not letters or letters == " ":
            continue
        known += 1
        stored = _fold(chr(int(raw[0])))
        if stored == letters or stored == letters[:1]:
            agree += 1
    return agree, known


def _evidence(candidate: EmbeddedMap, trace: dict) -> bool:
    """
    True when a trace is plainly misread, not merely read differently.

    Either glyphs store no real letter (U+FFFD, control, private-use or
    foreign-script codes), or the shapes are Arabic letters while the stored
    values are Latin letters, digits or symbols (the macOS case). A Latin
    trace whose shapes read as other Latin letters is far more likely read
    with the wrong subset than broken, so it never counts.
    """
    garbage = arabic_shape_latin_store = known = 0
    for raw in trace.get("chars") or []:
        gid = int(raw[1])
        if gid < 0:
            continue
        stored = chr(int(raw[0]))
        if _garbage(stored):
            garbage += 1
        letters = candidate.letters.get(gid)
        if not letters or letters.isspace():
            continue
        known += 1
        if _ARABIC.search(letters) and not _ARABIC.search(stored) and not stored.isspace():
            arabic_shape_latin_store += 1
    if garbage:
        return True
    return known >= 1 and arabic_shape_latin_store >= known * 0.5


def _choose(maps: list[EmbeddedMap], trace: dict) -> tuple[EmbeddedMap | None, bool]:
    """
    The subset a trace was drawn with, and whether its stored values are sound.

    A page can hold many fonts of one name, each numbering its glyphs its own
    way; reading a trace with the wrong one turns "The" into "Rhe". So:

    * A subset whose shapes agree with most stored letters is the one, and
      the font is healthy: only plainly broken glyphs are replaced.
    * When none agrees, the font map is broken. A single subset is taken; of
      several, the one whose glyph widths match the trace, and only when they
      match closely. Otherwise nothing is changed.
    """
    scored = []
    for candidate in maps:
        agree, known = _agreement(candidate, trace)
        scored.append((agree / known if known else 0.0, known, candidate))
    sound = [item for item in scored if item[1] >= 1 and item[0] >= 0.6]
    if sound:
        # One glyph that agrees is weaker evidence than 24 of 25: the share
        # is counted as if one more glyph agreed and one more did not.
        return max(
            sound,
            key=lambda item: ((item[0] * item[1] + 1) / (item[1] + 2), item[1], _width_share(item[2], trace)),
        )[2], True
    if not any(item[1] for item in scored):
        return None, True
    # The widths name one subset: take it, even if it knows only some glyphs.
    measured = [candidate for candidate in maps if _width_share(candidate, trace) >= 0.85 and _covers(candidate, trace) > 0]
    if len(measured) == 1:
        return (measured[0], False) if _evidence(measured[0], trace) else (None, True)
    # Broken, or read with a font this page names twice but only one of whose
    # copies could be matched: the glyph widths must say which subset it is.
    readable = [candidate for candidate in maps if _covers(candidate, trace) >= 0.9]
    # A subset whose copies of these glyphs are empty did not draw them: the
    # page shows ink there. Another subset of the same font that has their
    # shapes is the one.
    inked = [candidate for candidate in readable if _inked(candidate, trace) >= 0.9]
    if inked:
        readable = inked
    if not readable:
        return None, True
    # Several subsets that read this trace the same way: any of them will do.
    readings = {_reading(candidate, trace) for candidate in readable}
    if len(readings) == 1:
        chosen = readable[0]
    else:
        fitting = [candidate for candidate in readable if _width_share(candidate, trace) >= 0.85]
        if not fitting or len({_reading(candidate, trace) for candidate in fitting}) != 1:
            return None, True  # the subsets disagree and the widths do not settle it
        chosen = fitting[0]
    return (chosen, False) if _evidence(chosen, trace) else (None, True)  # the subsets disagree and the widths do not settle it


def _inked(candidate: EmbeddedMap, trace: dict) -> float:
    """Share of the trace's drawn glyphs that have a shape (not a blank) in this subset."""
    glyphs = [int(raw[1]) for raw in trace.get("chars") or [] if int(raw[1]) >= 0 and not chr(int(raw[0])).isspace()]
    if not glyphs:
        return 0.0
    return sum(1 for gid in glyphs if (candidate.letters.get(gid) or "").strip()) / len(glyphs)


def _covers(candidate: EmbeddedMap, trace: dict) -> float:
    """Share of the trace's drawn glyphs this subset knows the letters of."""
    glyphs = [int(raw[1]) for raw in trace.get("chars") or [] if int(raw[1]) >= 0 and not chr(int(raw[0])).isspace()]
    if not glyphs:
        return 0.0
    return sum(1 for gid in glyphs if gid in candidate.letters) / len(glyphs)


def _reading(candidate: EmbeddedMap, trace: dict) -> str:
    return "".join(candidate.letters.get(int(raw[1]), "?") for raw in trace.get("chars") or [] if int(raw[1]) >= 0)


def _width_share(candidate: EmbeddedMap, trace: dict) -> float:
    """Share of the trace's glyphs drawn exactly as wide as this subset's advances."""
    size = float(trace.get("size") or 0) or 1.0
    checked = good = 0
    for raw in trace.get("chars") or []:
        gid = int(raw[1])
        if gid < 0:
            continue
        checked += 1
        expected = candidate.advances.get(gid)
        if expected is None:
            continue
        drawn = float(raw[3][2]) - float(raw[3][0])
        if abs(drawn - expected * size / candidate.units) <= max(0.3, size * 0.03):
            good += 1
    return good / checked if checked else 0.0


def _widths_match(candidate: EmbeddedMap, trace: dict) -> bool:
    """True when the trace's glyph widths are this subset's advances, glyph for glyph."""
    size = float(trace.get("size") or 0) or 1.0
    checked = 0
    for raw in trace.get("chars") or []:
        gid = int(raw[1])
        if gid < 0:
            continue
        expected = candidate.advances.get(gid)
        if expected is None:
            return False
        drawn = float(raw[3][2]) - float(raw[3][0])
        if abs(drawn - expected * size / candidate.units) > max(0.3, size * 0.03):
            return False
        checked += 1
    return checked >= 3


def _stored_disagrees(maps: list[EmbeddedMap], traces: list[dict]) -> bool:
    """True when the PDF's own values for these glyphs often differ from their shapes."""
    total = wrong = 0
    for trace in traces:
        chosen = _pick(maps, trace)
        if chosen is None:
            continue
        for raw in trace.get("chars") or []:
            gid = int(raw[1])
            letters = chosen.letters.get(gid)
            if not letters:
                continue
            stored = _fold(chr(int(raw[0])))
            total += 1
            if stored != letters[:1] and stored != letters:
                wrong += 1
    return total >= 5 and wrong >= total * BROKEN_SHARE


def _next_completes(raw, trace: dict, letters: str) -> bool:
    """True when the PDF stored a ligature as its first letter plus a no-glyph second letter."""
    chars = list(trace.get("chars") or [])
    try:
        index = chars.index(raw)
    except ValueError:
        return False
    following = chars[index + 1] if index + 1 < len(chars) else None
    return bool(following and int(following[1]) < 0 and _fold(chr(int(following[0]))) == letters[1:])


def repaired_traces(page: fitz.Page, traces: list[dict]) -> list[dict]:
    """
    The page's text traces with the letters of broken fonts read from shape.

    Each repaired glyph keeps its position and size. Its text becomes the
    letter its shape draws; a lam-alef glyph becomes the two letters and the
    glyph that follows it on the same spot is dropped, as the PDF readers
    store a ligature. Arabic glyphs get an odd bidi level so the line is put
    back in reading order.
    """
    try:
        maps = page_maps(page)
    except Exception:
        return traces
    if not maps:
        return traces
    by_font: dict[str, list[dict]] = {}
    for trace in traces:
        key = _key_name(_base(str(trace.get("font") or "")))
        if int(trace.get("type") or 0) == 0 and key in maps:
            by_font.setdefault(key, []).append(trace)
    # Every font is checked glyph by glyph: a healthy font keeps all its
    # values, and a font with a few broken glyphs (a lam-alef stored as
    # U+FFFD) has just those glyphs read from their shapes.
    broken = set(by_font)
    if not broken:
        return traces
    # A font the page holds once, whose stored letters disagree with its
    # shapes across the page, is broken as a whole: Word 2013 wrote
    # "الشرة أ" for الشركة, Arabic letters stored for other Arabic shapes.
    # Each line alone may agree more than half the time by chance.
    whole: set[str] = set()
    for key, items in by_font.items():
        if len(maps.get(key) or []) != 1:
            continue
        agree = known = 0
        for trace in items:
            if _width_share(maps[key][0], trace) < 0.9:
                break
            a, k = _agreement(maps[key][0], trace)
            agree += a
            known += k
        else:
            if known >= 30 and agree < known * 0.85:
                whole.add(key)
    # First the traces long enough to name their subset on their own.
    decided: dict[int, tuple[EmbeddedMap | None, bool]] = {}
    anchors: list[tuple[str, float, float, EmbeddedMap, bool]] = []
    for index, trace in enumerate(traces):
        key = _key_name(_base(str(trace.get("font") or "")))
        if key not in broken or int(trace.get("type") or 0) != 0:
            continue
        glyphs = [raw for raw in trace.get("chars") or [] if int(raw[1]) >= 0 and not chr(int(raw[0])).isspace()]
        if key in whole:
            decided[index] = (maps[key][0], False)
            continue
        chosen, healthy = _choose(maps[key], trace)
        decided[index] = (chosen, healthy)
        if chosen is not None and len(glyphs) >= 3:
            x = sum(float(raw[2][0]) for raw in glyphs) / len(glyphs)
            anchors.append((key, float(glyphs[0][2][1]), x, chosen, healthy))
    # A trace of one or two glyphs can fit several subsets by chance: it
    # takes the subset of the nearest long trace of its font on its line.
    for index, trace in enumerate(traces):
        if index not in decided:
            continue
        glyphs = [raw for raw in trace.get("chars") or [] if int(raw[1]) >= 0 and not chr(int(raw[0])).isspace()]
        if not glyphs or len(glyphs) >= 3:
            continue
        key = _key_name(_base(str(trace.get("font") or "")))
        own, own_healthy = decided[index]
        if own is not None and own_healthy:
            agree, known = _agreement(own, trace)
            if known and agree == known:
                # A subset whose shapes say exactly what the trace stores
                # ("28" drawn as 2 and 8) is its own. A long trace beside it
                # on the line may be another subset of the same font, which
                # numbers its glyphs differently: read with that one, a
                # contents page's "28" became "3ء".
                continue
        y = float(glyphs[0][2][1])
        x = float(glyphs[0][2][0])
        near = [a for a in anchors if a[0] == key and abs(a[1] - y) <= 2.0]
        if not near:
            continue
        best = min(near, key=lambda a: abs(a[2] - x))
        subset = best[3]
        if all(int(raw[1]) in subset.letters for raw in glyphs):
            sound = _agreement(subset, trace)
            healthy = bool(sound[1]) and sound[0] / sound[1] >= 0.6
            if healthy or _evidence(subset, trace):
                decided[index] = (subset, healthy)
    fixed: list[dict] = []
    for index, trace in enumerate(traces):
        key = _key_name(_base(str(trace.get("font") or "")))
        if key not in broken or int(trace.get("type") or 0) != 0:
            fixed.append(trace)
            continue
        chosen, healthy = decided.get(index, (None, True))
        if chosen is None:
            fixed.append(trace)
            continue
        chars = []
        arabic = False
        changed = False
        last_letters = ""
        for raw in trace.get("chars") or []:
            gid = int(raw[1])
            if gid < 0:
                # The second letter of a ligature the PDF split itself; when
                # the shape already gave both letters it is not added again.
                if len(last_letters) > 1:
                    continue
                chars.append(tuple(raw))
                continue
            letters = chosen.letters.get(gid)
            stored = _fold(chr(int(raw[0])))
            if letters == KASHIDA:
                if not healthy:
                    # The bar is dropped; the letter before it takes its room,
                    # so no gap opens in the word ("حص ر" for حصر).
                    changed = True
                    if chars:
                        last = chars[-1]
                        box = raw[3]
                        merged = (min(float(last[3][0]), float(box[0])), min(float(last[3][1]), float(box[1])),
                                  max(float(last[3][2]), float(box[2])), max(float(last[3][3]), float(box[3])))
                        chars[-1] = (last[0], last[1], last[2], merged)
                    continue
                letters = None
            if letters == "\u064a" and stored == "\u0649":
                # A dotless final yeh is drawn by the alef maksura glyph too.
                letters = None
            # In a healthy font only a glyph with no real letter stored (U+FFFD,
            # a control code, a private-use or foreign-script code) is replaced,
            # or an Arabic shape stored as a digit, Latin letter or symbol.
            if healthy and letters and not (
                _garbage(chr(int(raw[0])))
                or (_ARABIC.search(letters) and not _ARABIC.search(stored) and not stored.isspace())
            ):
                letters = None
            if not letters or stored == letters or (len(letters) > 1 and stored == letters[0] and _next_completes(raw, trace, letters)):
                # The PDF's own value agrees with the shape: keep it as it is.
                last_letters = "" if not letters or len(letters) == 1 else ""
                chars.append(tuple(raw))
                continue
            last_letters = letters
            changed = True
            if _ARABIC.search(letters):
                arabic = True
            # A ligature drawn as two glyphs puts the second, with no width, on
            # the first one's origin. Stored as a no-glyph letter it joins the
            # first, so the pair is never turned around.
            box = raw[3]
            joined = (
                chars
                and abs(float(raw[2][0]) - float(chars[-1][2][0])) <= 0.8
                and abs(float(box[2]) - float(box[0])) <= 0.5
            )
            chars.append((ord(letters[0]), -1 if joined else gid, raw[2], raw[3]))
            for extra in letters[1:]:
                chars.append((ord(extra), -1, raw[2], raw[3]))
        if not changed:
            fixed.append(trace)
            continue
        copy = dict(trace)
        copy["chars"] = tuple(chars)
        if arabic and int(copy.get("bidi_lvl") or 0) % 2 == 0:
            copy["bidi_lvl"] = 1
        copy["_shape_repaired"] = True
        fixed.append(copy)
    return fixed
