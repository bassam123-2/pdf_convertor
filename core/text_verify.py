# -*- coding: utf-8 -*-
"""
Check the converted words against the page picture, with OCR.

The page check (core/page_check.py) holds the Word text against the PDF's
own text layer. That cannot catch a text layer that is itself wrong: a font
whose character map stores the wrong letters, or a reading fault that turns
a number around. This check reads the page as a person sees it, from its
picture (PaddleOCR, shipped with the tool), and looks for each word it sees
in the words the converter wrote for that page.

OCR makes its own mistakes, so the check only reports, it never rewrites:

- a number the picture shows that the page's Word text does not have
  (the reversed ٦٣ for ٣٦ is reported as reversed);
- a word the picture shows clearly that Word does not have, with the
  nearest word Word wrote in its place;
- the share of the page's words that agree. A page whose text layer is
  broken agrees on few words, and is reported as a whole.

Only words over the PDF's text are checked: a logo, a stamp or a signature
is a picture with no text, and Word has no text for it either.
"""

from __future__ import annotations

import difflib
import re
from dataclasses import dataclass, field

import fitz

DPI = 200
# OCR confidence (0-100) for a word to count, and for a word to be reported.
_COUNT_SCORE = 80.0
_REPORT_SCORE = 90.0
_NUMBER_SCORE = 70.0
# Below this a number is not read at all; between the two, only a number
# that Word has turned around is reported.
_NUMBER_FLOOR = 60.0
# Running header and footer bands: their words may be a picture in Word.
_CHROME = 0.08
# A page agreeing on fewer of its words than this is reported as a whole.
WEAK_PAGE = 0.8

_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_NUMBER = re.compile(r"\d+(?:[/\-.:,،]\d+)*")
_ARABIC = re.compile(r"[\u0600-\u06FF]")


@dataclass
class Mismatch:
    page: int
    seen: str  # what the page picture shows
    written: str  # the nearest thing Word has ("" when nothing is near)
    kind: str  # "number", "reversed_number", "word"
    box: tuple[float, float, float, float]  # PDF points
    score: float


@dataclass
class PageVerdict:
    page: int
    checked: int = 0
    agreed: int = 0
    mismatches: list[Mismatch] = field(default_factory=list)
    note: str = ""  # why the page was not checked

    @property
    def rate(self) -> float:
        return self.agreed / self.checked if self.checked else 1.0

    @property
    def weak(self) -> bool:
        return self.checked >= 20 and self.rate < WEAK_PAGE


def _fold(word: str) -> str:
    """One spelling for comparing with OCR: the letters OCR mixes up are one."""
    from core.quality_check import normalize_word

    word = re.sub(r"[^\w]|_", "", normalize_word(word.translate(_DIGITS)))
    return word.replace("ة", "ه").replace("ى", "ي").replace("ؤ", "و").replace("ئ", "ي")


def _numbers(text: str) -> list[str]:
    return [match.group(0) for match in _NUMBER.finditer(text.translate(_DIGITS))]


def _digits_only(number: str) -> str:
    return re.sub(r"\D", "", number)


def page_text(record, chrome=None) -> str:
    """Everything Word holds for one page, as one string."""
    from core.page_check import _texts

    pieces: list[str] = []
    _texts(getattr(record, "blocks", None) or [], pieces)
    payload = getattr(record, "faithful", None)
    if payload is not None:
        _texts(getattr(payload, "lines", None), pieces)
        _texts(getattr(payload, "tables", None), pieces)
    if chrome is not None:
        for part in (getattr(chrome, "header_text", None), getattr(chrome, "footer", None)):
            if isinstance(part, dict):
                pieces += [str(value) for value in part.values() if value]
        label = getattr(chrome, "footer_label", "")
        if label:
            pieces.append(str(label))
    return "\n".join(pieces)


def _over_text(rect: fitz.Rect, layer: list[fitz.Rect]) -> bool:
    """Most of the word's box lies on the PDF's own text (not on a drawing of words)."""
    area = max(1.0, rect.get_area())
    covered = 0.0
    for other in layer:
        if rect.intersects(other):
            covered += (rect & other).get_area()
            if covered >= 0.5 * area:
                return True
    return False


def pictures_of(record) -> list[fitz.Rect]:
    """Parts of the page Word shows as a picture: their words are in the picture, not the text."""
    boxes = [
        fitz.Rect(block.bbox) for block in (getattr(record, "blocks", None) or [])
        if type(block).__name__ == "ImageBlock" and getattr(block, "bbox", None)
        and getattr(block, "fit", "") != "page"
    ]
    # Words the converter left in the page picture (their font gives no
    # letters and OCR could not read them for sure).
    payload = getattr(record, "faithful", None)
    for box in getattr(payload, "kept_boxes", None) or []:
        boxes.append(fitz.Rect(box) + (-2.0, -2.0, 2.0, 2.0))
    return boxes


def check_page(page: fitz.Page, written: str, number: int, words=None, pictures: list | None = None) -> PageVerdict:
    """
    Hold the words of one PDF page's picture against the text Word has for it.
    `words` are the OCR words in PDF points (read here when not given).
    """
    verdict = PageVerdict(number)
    layer = [fitz.Rect(item[:4]) + (-1.0, -1.0, 1.0, 1.0) for item in page.get_text("words")]
    if not layer:
        verdict.note = "no text layer"
        return verdict
    if words is None:
        words = read_page(page)
        if words is None:
            verdict.note = "OCR not available"
            return verdict
    height = float(page.rect.height)
    folded = [_fold(raw) for raw in written.split()]
    bag: dict[str, int] = {}
    for word in folded:
        if word:
            bag[word] = bag.get(word, 0) + 1
    joined = "".join(folded)
    numbers = _numbers(written)
    digit_runs = {_digits_only(value) for value in numbers}
    plain = joined.translate(_DIGITS)
    pieces = []
    for text, rect, score in words:
        parts = text.split()
        if len(parts) <= 1:
            pieces.append((text, rect, score))
            continue
        # OCR read several words as one box: each is checked on its own,
        # with a share of the box by its length.
        total = sum(len(part) for part in parts) or 1
        right = rect.x1
        left = rect.x0
        x = left
        rtl = bool(_ARABIC.search(text))
        for part in parts:
            width = rect.width * len(part) / total
            if rtl:
                box = fitz.Rect(right - width, rect.y0, right, rect.y1)
                right -= width
            else:
                box = fitz.Rect(x, rect.y0, x + width, rect.y1)
                x += width
            pieces.append((part, box, score))
    for text, rect, score in pieces:
        if not _over_text(rect, layer):
            continue
        middle = fitz.Point((rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2)
        if pictures and any(picture.contains(middle) for picture in pictures):
            continue
        in_chrome = rect.y1 < height * _CHROME or rect.y0 > height * (1 - _CHROME)
        # Numbers first, with their own bar: a wrong number is the costliest
        # mistake, and OCR is less sure of digits between brackets.
        # A row of one digit (۰۰۰۰) is a dotted leader read as zeros.
        seen_numbers = [
            value for value in _numbers(text)
            if len(_digits_only(value)) >= 2 and not (len(set(_digits_only(value))) == 1 and len(_digits_only(value)) >= 3)
        ]
        if seen_numbers and score >= _NUMBER_FLOOR:
            verdict.checked += 1
            wrong = [value for value in seen_numbers if not _number_in(_digits_only(value), numbers, plain)]
            if not wrong:
                verdict.agreed += 1
                continue
            if in_chrome:
                verdict.checked -= 1
                continue
            if _second_look_agrees(page, rect, plain):
                # Read again alone and enlarged, the number is the one Word
                # has: the first reading dropped a dotted zero or took a
                # slash for a one.
                verdict.agreed += 1
                continue
            kind, near = _number_fault(wrong[0], digit_runs)
            if kind == "reversed_number" or score >= _NUMBER_SCORE:
                verdict.mismatches.append(Mismatch(number, text, _written_number(numbers, near, written) if near else "", kind, tuple(rect), score))
            continue
        if score < _COUNT_SCORE:
            continue
        word = _fold(text)
        if not word or not re.search(r"\w", word):
            continue
        verdict.checked += 1
        if bag.get(word, 0) > 0 or word in joined or _two_words(word, bag):
            if bag.get(word, 0) > 0:
                bag[word] -= 1
            verdict.agreed += 1
            continue
        if in_chrome or seen_numbers:
            verdict.checked -= 1
            continue
        if score >= _REPORT_SCORE and len(word) >= 3 and (_ARABIC.search(word) or len(word) >= 4):
            verdict.mismatches.append(Mismatch(number, text, word, "word", tuple(rect), score))
    # The nearest Word spelling, from the words no picture word took: the
    # wrong word is among them, a right word elsewhere on the page is not.
    leftover = sorted(word for word, count in bag.items() if count > 0)
    everything = sorted({word for word in folded if word})
    for item in verdict.mismatches:
        if item.kind != "word":
            continue
        near = difflib.get_close_matches(item.written, leftover, n=1, cutoff=0.5) or difflib.get_close_matches(item.written, everything, n=1, cutoff=0.5)
        item.written = _written_word(written, near[0]) if near else ""
    if not verdict.weak:
        # On a healthy page, a word that differs from Word's only in its dots
        # is OCR mixing up ت ن ي ئ, not a fault in the text.
        verdict.mismatches = [
            item for item in verdict.mismatches
            if item.kind != "word" or not item.written or not _ocr_slip(_fold(item.seen), _fold(item.written))
        ]
    return verdict


_SKELETON = str.maketrans({
    "ب": "ٮ", "ت": "ٮ", "ث": "ٮ", "ن": "ٮ", "ي": "ٮ", "ئ": "ٮ", "ى": "ٮ",
    "ج": "ح", "خ": "ح", "ذ": "د", "ز": "ر", "ش": "س", "ض": "ص", "ظ": "ط",
    "غ": "ع", "ف": "ڡ", "ق": "ڡ", "ة": "ه",
})


def _skeleton(word: str) -> str:
    return word.translate(_SKELETON)


def _two_words(word: str, bag: dict[str, int]) -> bool:
    """OCR read two words with no space between them."""
    return any(bag.get(word[:cut]) and bag.get(word[cut:]) for cut in range(2, len(word) - 1))


def _number_in(digits: str, numbers: list[str], plain: str) -> bool:
    """
    Word has this number, allowing for the two ways Arabic-Indic digits
    fool the eye: a slash looks like ١ (١٤٤٤/٠٢/٠٩ read ١٤٤٤١٠٢١٠٩), and a
    zero drawn as a dot is not seen at all. The order must still match,
    so a date turned round is still caught.
    """
    if digits in plain:
        return True
    import itertools

    for value in numbers:
        parts = re.split(r"[/\-.:,،]", value)
        if 1 < len(parts) <= 5:
            # Each separator seen as ١ or not seen at all, the parts in order.
            for joins in itertools.product(("", "1"), repeat=len(parts) - 1):
                candidate = parts[0] + "".join(join + part for join, part in zip(joins, parts[1:]))
                if digits and digits in candidate:
                    return True
        written = _digits_only(value)
        if len(digits) >= 5 and digits.count("0") < written.count("0") and digits.replace("0", "") == written.replace("0", ""):
            return True
    return False


def _second_look_agrees(page: fitz.Page, rect: fitz.Rect, plain: str) -> bool:
    """Read one number again, cut out and enlarged; True when Word has what it shows."""
    try:
        from core import paddle_ocr
    except Exception:
        return False
    zoom = 5.0
    pad = max(2.0, rect.height * 0.4)
    clip = fitz.Rect(rect.x0 - pad, rect.y0 - pad, rect.x1 + pad, rect.y1 + pad) & page.rect
    if clip.is_empty:
        return False
    try:
        words = paddle_ocr.read_either(page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False).tobytes("png")) or []
    except Exception:
        return False
    digits = "".join(_digits_only(value) for word in sorted(words, key=lambda item: -item.x1) for value in _numbers(word.text))
    if len(digits) < 2:
        return False
    if _number_in(digits, _numbers(plain), plain):
        return True
    # Pieces read apart (a dotted zero splits the number): each piece in
    # Word's number, in the order the picture shows them.
    pieces = [_digits_only(value) for word in words for value in _numbers(word.text) if len(_digits_only(value)) >= 2]
    return bool(pieces) and all(piece in plain for piece in pieces) and sum(map(len, pieces)) >= 4


def _ocr_slip(seen: str, written: str) -> bool:
    """
    The two spellings differ the way OCR misreads, not the way a broken
    font or a reading fault writes: only in dots, or by one letter that
    OCR dropped, added or mixed up. A letter Word has twice in a row where
    the picture shows it once is kept: that is how a stray glyph reads.
    """
    if _skeleton(seen) == _skeleton(written):
        return True
    if abs(len(seen) - len(written)) > 1:
        return False
    steps = [step for step in difflib.SequenceMatcher(None, seen, written, autojunk=False).get_opcodes() if step[0] != "equal"]
    if len(steps) != 1:
        return False
    tag, i1, i2, j1, j2 = steps[0]
    if tag == "replace":
        return i2 - i1 == 1 and j2 - j1 == 1
    # One letter more or less. Letters doubled across a whole font make the
    # page weak, and a weak page keeps every word on the list.
    return (tag == "insert" and j2 - j1 == 1) or (tag == "delete" and i2 - i1 == 1)


def _number_fault(value: str, runs: set[str]) -> tuple[str, str]:
    """Why a number is not in Word: turned around (digits or parts), or other."""
    digits = _digits_only(value)
    backwards = digits[::-1]
    if backwards != digits:
        for run in sorted(runs, key=len):
            if backwards in run:
                return "reversed_number", run
    parts = [_digits_only(part) for part in re.split(r"[/\-.:,،]", value) if part]
    if len(parts) >= 2:
        swapped = "".join(reversed(parts))
        near = difflib.get_close_matches(swapped, sorted(runs), n=1, cutoff=0.8)
        if near and swapped != digits:
            return "reversed_number", near[0]
    near = difflib.get_close_matches(digits, sorted(runs), n=1, cutoff=0.5)
    return "number", near[0] if near else ""


def _written_number(numbers: list[str], digits: str, written: str = "") -> str:
    """The number as Word writes it (its own digits), holding these digits."""
    for raw in written.split():
        for value in _numbers(raw):
            if _digits_only(value) == digits or digits in _digits_only(value):
                start = raw.translate(_DIGITS).find(value)
                return raw[start:start + len(value)] if start >= 0 else value
    for value in numbers:
        if _digits_only(value) == digits or digits in _digits_only(value):
            return value
    return digits


def _written_word(written: str, folded: str) -> str:
    for raw in written.split():
        if _fold(raw) == folded:
            return raw.strip("()[]{}.,:;،؛")
    return folded


def read_page(page: fitz.Page, dpi: int = DPI) -> list[tuple[str, fitz.Rect, float]] | None:
    """OCR words of one page, with their boxes in PDF points."""
    try:
        from core import paddle_ocr
    except Exception:
        return None
    png = page.get_pixmap(dpi=dpi).tobytes("png")
    found = paddle_ocr.read_either(png)
    if found is None:
        return None
    scale = 72.0 / dpi
    origin = page.rect
    return [
        (word.text, fitz.Rect(origin.x0 + word.x0 * scale, origin.y0 + word.y0 * scale, origin.x0 + word.x1 * scale, origin.y0 + word.y1 * scale), word.score)
        for word in found
    ]


def available() -> bool:
    try:
        from core import paddle_ocr

        return paddle_ocr.available()
    except Exception:
        return False


def verify_build(pdf_path, build, password: str = "", progress=None, cancel=None) -> list[PageVerdict]:
    """
    Check every converted page of a Word build against its PDF page picture.
    progress(done, total) is called after each page; cancel() stops early.
    """
    verdicts: list[PageVerdict] = []
    document = fitz.open(pdf_path) if not isinstance(pdf_path, fitz.Document) else pdf_path
    try:
        if document.needs_pass and password:
            document.authenticate(password)
        if document is not pdf_path:
            from core.pdf_loader import upright_pages

            upright_pages(document)
        records = [record for record in build.pages if getattr(record, "number", 0)]
        total = len(records)
        for done, record in enumerate(records, 1):
            if cancel is not None and cancel():
                break
            number = int(record.number)
            if getattr(record, "kind", "digital") == "scan" or not 1 <= number <= document.page_count:
                verdicts.append(PageVerdict(number, note="read from its picture already"))
            else:
                page = document[number - 1]
                try:
                    verdicts.append(check_page(page, page_text(record, build.chrome), number, pictures=pictures_of(record)))
                except Exception as exc:  # one bad page does not stop the check
                    verdicts.append(PageVerdict(number, note=f"not checked: {exc}"))
            if progress is not None:
                progress(done, total)
    finally:
        if document is not pdf_path:
            document.close()
    return verdicts


def summary(verdicts: list[PageVerdict]) -> dict:
    checked = sum(item.checked for item in verdicts)
    agreed = sum(item.agreed for item in verdicts)
    return {
        "pages": len([item for item in verdicts if item.checked]),
        "checked": checked,
        "agreed": agreed,
        "rate": agreed / checked if checked else 1.0,
        "weak_pages": [item.page for item in verdicts if item.weak],
        "numbers": [m for item in verdicts for m in item.mismatches if m.kind != "word"],
        "words": [m for item in verdicts for m in item.mismatches if m.kind == "word"],
    }
