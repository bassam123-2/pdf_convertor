# -*- coding: utf-8 -*-
"""Arabic letters for the Word engine.

Presentation forms are folded to ordinary Unicode. A lam-alef ligature stays
one unit. Word applies the paragraph direction later, so this module does not
reverse a line a second time.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass

_BIDI_MARKS = (
    "\u200e",  # left-to-right mark
    "\u200f",  # right-to-left mark
    "\u202a",  # left-to-right embedding
    "\u202b",  # right-to-left embedding
    "\u202c",  # pop directional formatting
    "\u202d",  # left-to-right override
    "\u202e",  # right-to-left override
    "\u2066",  # left-to-right isolate
    "\u2067",  # right-to-left isolate
    "\u2068",  # first-strong isolate
    "\u2069",  # pop directional isolate
)


def _is_arabic(char: str) -> bool:
    """Arabic letters, including the presentation forms some PDFs still store."""
    code = ord(char)
    return (
        0x0600 <= code <= 0x06FF
        or 0x0750 <= code <= 0x077F
        or 0x08A0 <= code <= 0x08FF
        or 0xFB50 <= code <= 0xFDFF
        or 0xFE70 <= code <= 0xFEFF
    )


# Letters that mark Urdu or Sindhi. A real heh doachashmee belongs with them.
# A presentation form of that letter inside ordinary Arabic is a bad font map.
_URDU_BASE = frozenset(
    chr(code)
    for code in (
        0x0679,
        0x067E,
        0x0686,
        0x0688,
        0x0691,
        0x06A9,
        0x06AF,
        0x06BA,
        0x06BE,
        0x06C1,
        0x06C2,
        0x06C3,
        0x06D2,
        0x06D3,
    )
)


def _fold_doachashmee_forms(text: str) -> str:
    """
    Map a presentation form of heh doachashmee to ordinary heh.

    NFKC turns U+FBAB into U+06BE and then stops. That is the right letter
    in Urdu. In an Arabic run the font stored the ordinary heh under the
    doachashmee presentation form, which is visible because the rest of the
    run has no Urdu letters. The base letter U+06BE is left as it is.
    """
    if any(char in _URDU_BASE for char in text):
        return text
    folded = []
    for char in text:
        if char != "\u06be" and unicodedata.normalize("NFKC", char) == "\u06be":
            folded.append("\u0647")
        else:
            folded.append(char)
    return "".join(folded)


def plain_arabic(text: str) -> str:
    """
    Return the string Word should store.

    NFKC folds Arabic presentation forms (isolated, initial, medial, final)
    back to the standard letters. The character order is left unchanged.
    There is no reversing step: Word's own right-to-left layout is the only
    reorder, so the letters are not flipped twice.
    """
    if not text:
        return ""
    cleaned = _fold_doachashmee_forms(text)
    cleaned = unicodedata.normalize("NFKC", cleaned)
    for mark in _BIDI_MARKS:
        cleaned = cleaned.replace(mark, "")
    cleaned = cleaned.replace("\xa0", " ").replace("\u00ad", "")
    cleaned = re.sub(r"[ \t]+", " ", cleaned)
    return cleaned.strip()


def _arabic_count(text: str) -> int:
    return sum(1 for char in text if _is_arabic(char))


@dataclass
class _Atom:
    """One letter, or a lam-alef ligature that shares a single origin."""

    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    origin_x: float
    origin_y: float
    level: int
    size: float
    bold: bool
    color: str = ""
    # The PDF's own font name and flags for this glyph, and that font's space
    # width in points. Empty for words that came from the picture reader.
    font: str = ""
    italic: bool = False
    flags: int = 0
    space: float = 0.0


def _keep_visual_order(atoms: list[_Atom]) -> str:
    """Join the line from the left. Used when the PDF already stored logical text."""
    ordered = sorted(atoms, key=lambda atom: (atom.x0, atom.origin_x))
    return "".join(atom.text for atom in ordered)


_LEADER = re.compile(r"[.\u2026\u00b7_]{3,}")
_LIST_MARK = re.compile(r"^\s*([-.)–])(\d{1,3})\s*$")


def _split_wide_gaps(runs: list[tuple[bool, list[_Atom]]]) -> list[tuple[bool, list[_Atom], bool]]:
    """
    Cut a left-to-right run where a wide gap opens and one side holds no
    English word: (odd, glyphs, standalone).

    In "التاريخ : 2026/12/10" the colon and the date are both left to right,
    but they stand apart on the page; read as one run the colon followed the
    date. Each standalone piece keeps its own place in the right-to-left line.
    """
    out: list[tuple[bool, list[_Atom], bool]] = []
    for odd, group in runs:
        if not odd and _LIST_MARK.match("".join(atom.text for atom in group)):
            # A list number set apart from its Arabic line by a tab.
            out.append((odd, group, True))
            continue
        if odd or len(group) < 2:
            out.append((odd, group, False))
            continue
        pieces: list[list[_Atom]] = [[group[0]]]
        for atom in group[1:]:
            last = pieces[-1][-1]
            size = max(4.0, float(atom.size or 0) or 10.0)
            inked = [item for item in pieces[-1] if item.text.strip()]
            if (
                atom.text.strip()
                and inked
                and atom.x0 - inked[-1].x1 > max(4.0, size * 0.6)
            ):
                pieces.append([atom])
            else:
                pieces[-1].append(atom)
        texts = ["".join(item.text for item in piece) for piece in pieces]
        latin = [bool(re.search(r"[A-Za-z]", text)) for text in texts]
        leader = any(_LEADER.search(text) for text in texts)
        if leader and not all(latin):
            # A contents line "title ....... 28": the dots and the page number
            # were painted as one left-to-right run, so read as one they put
            # the number before the dots ("title 28 ......"). In a
            # right-to-left line the dots are their own piece, between the
            # title and the number.
            parts = _leader_parts(group)
            if len(parts) > 1:
                for part in parts:
                    out.append((odd, part, True))
                continue
        if len(pieces) == 1 or all(latin) or leader:
            # A contents line's dot leader keeps its page number beside it.
            out.append((odd, group, False))
            continue
        for piece in pieces:
            out.append((odd, piece, True))
    return out


_LEADER_CHARS = set(".\u2026\u00b7_")


def _leader_parts(group: list[_Atom]) -> list[list[_Atom]]:
    """
    A run cut where its dot leader starts and ends. Spaces stay with the
    piece before them. Only a leader with a number or word beside it is cut.
    """
    parts: list[list[_Atom]] = []
    kinds: list[bool] = []
    for atom in group:
        text = atom.text.strip()
        if not text:
            if parts:
                parts[-1].append(atom)
            else:
                parts.append([atom])
                kinds.append(False)
            continue
        dots = all(char in _LEADER_CHARS for char in text)
        if parts and kinds[-1] == dots:
            parts[-1].append(atom)
        else:
            parts.append([atom])
            kinds.append(dots)
    inked = [part for part in parts if any(atom.text.strip() for atom in part)]
    leaders = [
        part for part, dots in zip(parts, kinds)
        if dots and len("".join(atom.text.strip() for atom in part)) >= 3
    ]
    if not leaders or len(inked) < 2:
        return [group]
    return parts


_DIGITS = set("0123456789\u0660\u0661\u0662\u0663\u0664\u0665\u0666\u0667\u0668\u0669"
              "\u06F0\u06F1\u06F2\u06F3\u06F4\u06F5\u06F6\u06F7\u06F8\u06F9")


def _is_digit(atom: _Atom) -> bool:
    text = atom.text.strip()
    return bool(text) and all(char in _DIGITS for char in text)


def _level_runs(ordered: list[_Atom]) -> list[tuple[bool, list[_Atom]]]:
    """
    Glyphs in painted order, grouped by direction. Digits that touch stay
    one number even when the PDF gave them different levels: "202" and "٦"
    painted side by side are 202٦, not ٦202.
    """
    runs: list[tuple[bool, list[_Atom]]] = []
    for atom in ordered:
        odd = atom.level % 2 == 1
        if runs and _is_digit(atom) and _is_digit(runs[-1][1][-1]):
            last = runs[-1][1][-1]
            if atom.x0 - last.x1 <= max(1.5, float(atom.size or 10.0) * 0.25):
                runs[-1][1].append(atom)
                continue
        if runs and runs[-1][0] == odd:
            runs[-1][1].append(atom)
        else:
            runs.append((odd, [atom]))
    return runs


def _peel_neutrals(runs: list[tuple[bool, list[_Atom]]]) -> list[tuple[bool, list[_Atom]]]:
    """
    In a right-to-left line, the spaces and marks at the two ends of an
    English run (a colon, a bracket) belong to the Arabic around it. Read
    with the English word, "الإلكتروني: (CFC@SAMA.GOV.SA)" became
    "الإلكتروني(CFC@SAMA.GOV.SA) :". Only runs with Latin letters are cut.
    """
    out: list[tuple[bool, list[_Atom]]] = []
    for odd, group in runs:
        if odd or not any(re.search(r"[A-Za-z]", atom.text) for atom in group):
            out.append((odd, group))
            continue
        strong = [index for index, atom in enumerate(group) if any(char.isalnum() for char in atom.text)]
        first, last = strong[0], strong[-1]
        if group[:first]:
            out.append((True, group[:first]))
        out.append((odd, group[first : last + 1]))
        if group[last + 1 :]:
            out.append((True, group[last + 1 :]))
    return out


_NUMBER_JOINS = {"/", ".", ":", ",", "-", "\u060C", "\u066B", "\u066C"}


def _reversed_keeping_numbers(group: list[_Atom]) -> list[_Atom]:
    """
    A right-to-left run in reading order. A number inside it is still read
    from its left end, Arabic-Indic digits too: reversed with the letters,
    the digits of (م/٣٦) became (م/٦٣).
    """
    # A separator between two digits (١٤١٤/٠٢/١٥, ٢١.١.٥) belongs to the
    # number: taken as a mark of its own, the date came out ١٥/٠٢/١٤١٤.
    inside: set[int] = set()
    for index in range(1, len(group) - 1):
        if group[index].text.strip() in _NUMBER_JOINS and _is_digit(group[index - 1]) and _is_digit(group[index + 1]):
            inside.add(id(group[index]))
    out: list[_Atom] = []
    digits: list[_Atom] = []
    for atom in reversed(group):
        if _is_digit(atom) or id(atom) in inside:
            digits.append(atom)
            continue
        if digits:
            out.extend(reversed(digits))
            digits = []
        out.append(atom)
    if digits:
        out.extend(reversed(digits))
    return out


def _standalone_text(text: str) -> str:
    """A list number painted "-1" on the right of an Arabic line is read "1-"."""
    found = _LIST_MARK.match(text)
    if found:
        return found.group(2) + found.group(1)
    return text


def _rtl_from_visual(atoms: list[_Atom]) -> str:
    """
    Turn one visual line into logical Unicode.

    Glyphs are painted from the left. An Arabic run is reversed so the word
    starts with its first letter, and a lam-alef unit is reversed as a whole
    so لا stays لا. An English run painted on the same line, such as an email
    address, stays left to right. The runs are then read from the right, which
    is where an Arabic sentence starts.
    """
    ordered = sorted(atoms, key=lambda atom: (atom.x0, atom.origin_x))
    runs = _level_runs(ordered)
    if any(odd for odd, _group in runs):
        runs = _peel_neutrals(runs)
    pieces: list[tuple[bool, str, bool]] = []
    for odd, group, alone in _split_wide_gaps(runs):
        sequence = _reversed_keeping_numbers(group) if odd else _ltr_in_rtl(list(group))
        text = "".join(atom.text for atom in sequence)
        if not odd:
            text = _unmirror_latin(text)
        if alone:
            text = _standalone_text(text)
        pieces.append((odd, text, alone))
    groups: list[tuple[bool, list[str]]] = []
    previous_alone = False
    for odd, text, alone in pieces:
        if not odd and not alone and not previous_alone and groups and groups[-1][0] is False:
            groups[-1][1].append(text)
        else:
            groups.append((odd, [text]))
        previous_alone = alone
    groups.reverse()
    return _spaced_join(["".join(parts) for _odd, parts in groups], [alone for *_rest, alone in pieces])


def _ltr_in_rtl(sequence: list[_Atom]) -> list[_Atom]:
    """
    A left-to-right run inside a right-to-left line: a space glyph painted on
    its right comes before it in reading order, one on its left after it.
    "للعام 2026" was read "للعام2026 ". A word that carries its own space
    (an OCR word) keeps it where it is.
    """
    start = 0
    while start < len(sequence) and not sequence[start].text.strip():
        start += 1
    end = len(sequence)
    while end > start and not sequence[end - 1].text.strip():
        end -= 1
    if start >= end or (start == 0 and end == len(sequence)):
        return sequence
    if _LEADER.search("".join(atom.text for atom in sequence)):
        # A contents line's dot leader is laid out as drawn.
        return sequence
    return sequence[end:] + sequence[start:end] + sequence[:start]


def _needs_space(before: str, after: str) -> bool:
    """Two pieces read apart need a space where neither brings one."""
    return bool(before) and bool(after) and not before[-1:].isspace() and not after[:1].isspace()


def _spaced_join(parts: list[str], alone: list[bool]) -> str:
    """Join the groups of a line; a space goes between pieces that stood apart."""
    if not any(alone):
        return "".join(parts)
    text = ""
    for part in parts:
        if text and part and _needs_space(text, part):
            text += " "
        text += part
    return text


def _clone_atom(atom: _Atom) -> _Atom:
    # The copy keeps the atom's kind (a word read from the picture stays one).
    return type(atom)(
        atom.text,
        atom.x0,
        atom.y0,
        atom.x1,
        atom.y1,
        atom.origin_x,
        atom.origin_y,
        atom.level,
        atom.size,
        atom.bold,
        getattr(atom, "color", ""),
        getattr(atom, "font", ""),
        getattr(atom, "italic", False),
        getattr(atom, "flags", 0),
        getattr(atom, "space", 0.0),
    )


def _is_mark(text: str) -> bool:
    """A vowel or tanween drawn on top of a letter, not a letter of its own."""
    return bool(text) and all(unicodedata.category(char) == "Mn" for char in text)


# Parentheses in an Arabic line are often painted mirrored: ")" on the left
# of an English phrase and "(" on its right. Logical text opens on the left.
_CLOSING_TO_OPEN = {")": "(", "]": "[", "}": "{"}
_ARABIC_LETTER = re.compile("[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]")


def _drop_covered_spaces(atoms: list[_Atom]) -> list[_Atom]:
    """
    Drop a space that is painted on top of a letter.

    Those spaces are duplicates. Leaving them in splits للإنقاذ into
    للإنقا ذ and البحث into البح ث.
    """
    letters = [atom for atom in atoms if atom.text.strip()]
    kept = []
    for atom in atoms:
        if atom.text.strip():
            kept.append(atom)
            continue
        if atom.x1 <= atom.x0:
            continue
        covered = False
        center = (atom.x0 + atom.x1) / 2.0
        # Near a letter's edge the space may be a real one that the font
        # kerns into the next letter ("عضو اللجنة"): it is a duplicate only
        # when the letters on both sides of that edge touch.
        inset = min(0.4 * (atom.x1 - atom.x0), 1.0)
        for letter in letters:
            if not (letter.x0 - 0.4 <= center <= letter.x1 + 0.4):
                continue
            if not _ARABIC_LETTER.search(letter.text):
                # Latin letters keep the old rule: a space over a letter is a duplicate.
                covered = True
                break
            if letter.x0 + inset <= center <= letter.x1 - inset:
                covered = True
                break
            edge = letter.x0 if center < (letter.x0 + letter.x1) / 2.0 else letter.x1
            # Joined letters meet or overlap; a gap of even a few tenths
            # of a point is the white of a word break.
            if edge == letter.x0:
                touching = any(
                    other is not letter and edge - 0.1 <= other.x1 <= edge + 2.0 and other.x0 < edge
                    and min(other.y1, letter.y1) - max(other.y0, letter.y0) > 0
                    for other in letters
                )
            else:
                touching = any(
                    other is not letter and edge - 2.0 <= other.x0 <= edge + 0.1 and other.x1 > edge
                    and min(other.y1, letter.y1) - max(other.y0, letter.y0) > 0
                    for other in letters
                )
            if touching:
                covered = True
                break
        if not covered:
            kept.append(atom)
    return kept


def _bind_marks(atoms: list[_Atom]) -> list[_Atom]:
    """Put each vowel on the letter it is drawn on, after that letter."""
    marks = [atom for atom in atoms if _is_mark(atom.text)]
    others = [atom for atom in atoms if not _is_mark(atom.text)]
    bases = [atom for atom in others if atom.text.strip()]
    for mark in marks:
        if not bases:
            others.append(mark)
            continue
        anchor = mark.origin_x if mark.x1 <= mark.x0 else (mark.x0 + mark.x1) / 2.0
        covering = [base for base in bases if base.x0 - 1.0 <= anchor <= base.x1 + 1.0]
        host = min(
            covering or bases,
            key=lambda base: abs(((base.x0 + base.x1) / 2.0) - anchor),
        )
        host.text += mark.text
    return others


def _adopt_latin_brackets(atoms: list[_Atom]) -> list[_Atom]:
    """A closing bracket just left of an English word belongs to that word."""
    ordered = sorted(atoms, key=lambda atom: (atom.x0, atom.origin_x))
    for index, atom in enumerate(ordered):
        if atom.text not in _CLOSING_TO_OPEN:
            continue
        nxt = None
        for later in ordered[index + 1 :]:
            if later.text.strip():
                nxt = later
                break
        if nxt is None:
            continue
        latin = any(char.isascii() and char.isalnum() for char in nxt.text)
        if latin and nxt.level % 2 == 0:
            atom.level = nxt.level
    return ordered


_SWAP_BRACKETS = str.maketrans("()[]{}", ")(][}{")


def _brackets_reversed(text: str) -> bool:
    """
    True when a line's brackets close before they open: ")المرفق(".

    Some PDF writers store the bracket a reader sees, not the one the text
    means; turned into logical order, every pair then comes out backwards.
    A line read right is never below zero open brackets.
    """
    depth = 0
    seen = False
    for char in text:
        if char in "([{":
            depth += 1
            seen = True
        elif char in ")]}":
            depth -= 1
            seen = True
            if depth < 0:
                return True
    return False


def _unmirror_line(text: str) -> str:
    """Every bracket of a line whose pairs came out backwards, turned round."""
    opens = sum(text.count(char) for char in "([{")
    closes = sum(text.count(char) for char in ")]}")
    # Only whole pairs: a lone ")" after a list letter (أ) stays as it is.
    if opens == closes and _brackets_reversed(text) and not _brackets_reversed(text.translate(_SWAP_BRACKETS)):
        return text.translate(_SWAP_BRACKETS)
    return text


def _unmirror_latin(text: str) -> str:
    """Turn a visually mirrored English phrase ")Alkal, 2021(" back into "(Alkal, 2021)"."""
    if len(text) >= 2 and text[0] in _CLOSING_TO_OPEN and text[-1] == _CLOSING_TO_OPEN[text[0]]:
        return text[-1] + text[1:-1] + text[0]
    return text


def _drop_phantom_alef(atoms: list[_Atom]) -> list[_Atom]:
    """
    Drop a zero-width alef sitting on a lam-alef ligature.

    The ligature already contains its alef. The extra alef has no width, and
    leaving it turns أولاً into أولاا and أهلاً into أهلاا.
    """
    hosts = [
        atom
        for atom in atoms
        if "ل" in atom.text and "ا" in atom.text and (atom.x1 - atom.x0) > 0.8
    ]
    if not hosts:
        return atoms
    kept = []
    for atom in atoms:
        width = atom.x1 - atom.x0
        if (
            atom.text == "ا"
            and width <= 0.8
            and any(host.x0 - 1.5 <= atom.origin_x <= host.x1 + 1.5 for host in hosts)
        ):
            continue
        kept.append(atom)
    return kept


# A comma or hyphen between two numbers is neutral. An odd bidi level on that
# mark splits 1,500 into 500,1 and 2021-2022 into 2022-2021.
_LTR_SEPARATORS = set(",-–—−/:;.+%")
_QUOTES = set("\"'«»“”")


def _neighbor_atom(ordered: list[_Atom], index: int, step: int) -> _Atom | None:
    cursor = index + step
    while 0 <= cursor < len(ordered):
        if ordered[cursor].text.strip():
            return ordered[cursor]
        cursor += step
    return None


def _is_ltr_token(atom: _Atom) -> bool:
    """Digits or English, not an Arabic word that happens to contain a digit."""
    text = atom.text.strip()
    if not text or any(_is_arabic(char) for char in text):
        return False
    return any(char.isascii() and char.isalnum() for char in text)


def _single_arabic_letter(atom: _Atom) -> bool:
    letters = [char for char in atom.text if _is_arabic(char)]
    return len(letters) == 1 and len(atom.text.strip()) <= 2


def _adopt_ltr_separators(atoms: list[_Atom]) -> list[_Atom]:
    """Keep a comma, hyphen, or slash with the numbers on either side of it."""
    ordered = sorted(atoms, key=lambda atom: (atom.x0, atom.origin_x))
    for index, atom in enumerate(ordered):
        text = atom.text.strip()
        if len(text) != 1 or text not in _LTR_SEPARATORS:
            continue
        previous = _neighbor_atom(ordered, index, -1)
        nxt = _neighbor_atom(ordered, index, 1)
        if previous is None or nxt is None:
            continue
        if _is_ltr_token(previous) and _is_ltr_token(nxt):
            atom.level = 0 if previous.level % 2 else previous.level
    return ordered


def _bind_quotes(atoms: list[_Atom]) -> list[_Atom]:
    """A quote wrapped around one Arabic letter stays on that letter's side."""
    ordered = sorted(atoms, key=lambda atom: (atom.x0, atom.origin_x))
    for index, atom in enumerate(ordered):
        if atom.text.strip() not in _QUOTES:
            continue
        host = None
        for candidate in (
            _neighbor_atom(ordered, index, 1),
            _neighbor_atom(ordered, index, -1),
        ):
            if candidate is not None and _single_arabic_letter(candidate):
                host = candidate
                break
        if host is not None:
            atom.level = host.level
    return ordered


def _prepare_atoms(atoms: list[_Atom]) -> list[_Atom]:
    """Copy the glyphs and apply the repairs that must happen before reordering."""
    prepared = _drop_covered_spaces([_clone_atom(atom) for atom in atoms])
    prepared = _drop_phantom_alef(prepared)
    prepared = _bind_marks(prepared)
    prepared = _adopt_latin_brackets(prepared)
    prepared = _adopt_ltr_separators(prepared)
    return _bind_quotes(prepared)


def _logical_text(atoms: list[_Atom]) -> str:
    """
    Read one line the way the PDF marked it.

    An odd bidi level means the glyph was painted from the left and has to be
    turned back into logical Arabic. A lexical score is not used here: a
    reversed word such as للاخ starts with لل and would otherwise beat the
    real reading واستخدموا معامل ارتباط بيرسون من خلال فحص.
    """
    if not atoms:
        return ""
    atoms = _prepare_atoms(atoms)
    kept = plain_arabic(_keep_visual_order(atoms))
    if any(atom.level % 2 == 1 for atom in atoms):
        restored = plain_arabic(_rtl_from_visual(atoms))
        if restored:
            return _unmirror_line(restored)
    return kept


def _logical_pieces(atoms: list[_Atom], ltr_base: bool = False) -> tuple[list[tuple[_Atom, str]], bool]:
    """
    The glyphs of one line in the order `_logical_text` reads them.

    Each glyph comes with the text it adds, so a caller can keep the glyph's
    font and color next to its letters. The second value is True when the
    line was turned from visual order, which is when it reads from the right.
    Joining the pieces gives the string `_logical_text` cleans up. A caller
    that needs the styles compares the two and falls back to the plain string
    when they differ.

    With `ltr_base`, the line is an English line that holds Arabic words.
    Each Arabic word is turned back into logical order and the line still
    reads from the left, so the sentence is not stored back to front.
    """
    if not atoms:
        return [], False
    prepared = _prepare_atoms(atoms)
    ordered = sorted(prepared, key=lambda atom: (atom.x0, atom.origin_x))
    if not any(atom.level % 2 == 1 for atom in prepared):
        return [(atom, atom.text) for atom in ordered], False
    runs = _level_runs(ordered)
    if ltr_base:
        flat: list[tuple[_Atom, str]] = []
        for odd, group in runs:
            sequence = _reversed_keeping_numbers(group) if odd else list(group)
            flat.extend((atom, atom.text) for atom in sequence)
        return flat, False
    runs = _peel_neutrals(runs)
    pieces: list[tuple[bool, list[tuple[_Atom, str]]]] = []
    alone_flags: list[bool] = []
    for odd, group, alone in _split_wide_gaps(runs):
        sequence = _reversed_keeping_numbers(group) if odd else list(group)
        if not odd:
            sequence = _ltr_in_rtl(sequence)
        items = [(atom, atom.text) for atom in sequence]
        if alone:
            text = "".join(part for _atom, part in items)
            turned = _standalone_text(text)
            if turned != text and len(items) == 2:
                items = [(items[1][0], items[1][1]), (items[0][0], items[0][1])]
            elif turned != text:
                items = [(items[0][0], turned)] + [(atom, "") for atom, _part in items[1:]]
            items = [("ALONE", "")] + items
        if not odd and len(items) >= 2:
            inked = [index for index, (_atom, part) in enumerate(items) if part.strip()]
            if len(inked) >= 2:
                head, tail = inked[0], inked[-1]
                text = "".join(part for _atom, part in items[head : tail + 1])
                first, last = items[head], items[tail]
                mirrored = (
                    len(text) >= 2
                    and text[0] in _CLOSING_TO_OPEN
                    and text[-1] == _CLOSING_TO_OPEN[text[0]]
                )
                # ")Alkal, 2021(" is stored mirrored. The two brackets trade places.
                if mirrored and len(first[1]) == 1 and len(last[1]) == 1:
                    items[head] = (first[0], last[1])
                    items[tail] = (last[0], first[1])
        pieces.append((odd, items))
    groups: list[tuple[bool, list[list[tuple[_Atom, str]]]]] = []
    previous_alone = False
    for odd, items in pieces:
        alone = bool(items) and items[0][0] == "ALONE"
        if alone:
            items = items[1:]
        if not odd and not alone and not previous_alone and groups and groups[-1][0] is False:
            groups[-1][1].append(items)
        else:
            groups.append((odd, [items]))
        previous_alone = alone
    groups.reverse()
    flat = []
    for _odd, parts in groups:
        chunk = [item for items in parts for item in items]
        if flat and chunk and _needs_space(flat[-1][1], chunk[0][1]):
            atom = chunk[0][0]
            chunk[0] = (atom, " " + chunk[0][1])
        flat.extend(chunk)
    joined = "".join(part for _atom, part in flat)
    if _unmirror_line(joined) != joined:
        flat = [(atom, part.translate(_SWAP_BRACKETS)) for atom, part in flat]
    return flat, True


