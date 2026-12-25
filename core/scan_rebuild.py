# -*- coding: utf-8 -*-
"""
A scanned page, rebuilt as a text page: the words where they were, in
their colour, size and weight, the coloured boxes and the lines as shapes,
the logo and the signature as pictures.

A scan has no text layer, so the editable layout used to get only the
words: every heading, colour, bar and table rule was lost. A printed page
(a letter, a report) is regular enough to be measured from its picture:

    words      PaddleOCR (or the other readers) with their boxes
    colour     the ink inside each word box, against the paper around it
    bold       how thick the strokes are, against the page's own body text
    size       the width the word takes, in the output font
    boxes      large areas of one colour (a banner, a date bar, shading)
    lines      long thin runs of ink (table rules, an underline)
    pictures   ink that is none of these (a logo, a signature, a stamp)

The rebuilt page then goes through the same reader as a digital PDF, which
already turns fills, colours, bold, tables and headings into Word. Only a
page the reader is sure of is rebuilt: a form keeps its own route, and a
page of handwriting or a poor scan keeps the plain reading.

Arabic pages are not rebuilt yet: written into a PDF without shaping, their
letters would not join. They keep the plain reading.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path

import fitz

_ZOOM = 3.0  # 216 dpi: a 9 pt letter is 27 pixels high
_ARABIC = re.compile(r"[؀-ۿݐ-ݿﭐ-﷿ﹰ-﻿]")


@dataclass
class _Word:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    conf: float
    color: tuple = (0.0, 0.0, 0.0)
    stroke: float = 0.0
    bold: bool = False
    size: float = 10.0
    baseline: float = 0.0
    on_fill: bool = False
    # The largest size the line spacing leaves room for (0: no limit).
    cap: float = 0.0


@dataclass
class Rebuilt:
    document: fitz.Document
    page: fitz.Page
    words: int = 0
    fills: int = 0
    lines: int = 0
    pictures: int = 0
    notes: list[str] = field(default_factory=list)


def _picture(page: fitz.Page):
    import numpy as np

    pix = page.get_pixmap(matrix=fitz.Matrix(_ZOOM, _ZOOM), alpha=False, colorspace=fitz.csRGB)
    image = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.stride)[:, : pix.width * 3]
    return image.reshape(pix.height, pix.width, 3).copy()


def _px(value: float) -> int:
    return int(round(value * _ZOOM))


def _clip(image, x0: float, y0: float, x1: float, y1: float):
    height, width = image.shape[:2]
    return image[max(0, _px(y0)): min(height, _px(y1)), max(0, _px(x0)): min(width, _px(x1))]


def _distance(pixels, colour) -> "object":
    import numpy as np

    # 16-bit sums are exact here (at most 3 x 255) and far quicker than 64-bit.
    return np.abs(pixels.astype(np.int16) - np.array(colour, dtype=np.int16)).sum(axis=-1, dtype=np.int16)


def _snap(rgb) -> tuple:
    """A colour as the scan shows it, with near-black and near-white made exact."""
    r, g, b = (int(v) for v in rgb)
    spread = max(r, g, b) - min(r, g, b)
    light = (r + g + b) / 3
    # Only what is really black is black: dark brown headings (95,85,68 at
    # the stroke's core) keep their colour, body type (0-30) does not.
    if spread < 30 and light < 55:
        return (0.0, 0.0, 0.0)
    if spread < 30 and light > 215:
        return (1.0, 1.0, 1.0)
    return (r / 255.0, g / 255.0, b / 255.0)


def _snap_fill(rgb) -> tuple:
    """A bar's colour: only a true black or white is made exact (a navy bar stays navy)."""
    r, g, b = (int(v) for v in rgb)
    spread = max(r, g, b) - min(r, g, b)
    light = (r + g + b) / 3
    if spread < 12 and light < 24:
        return (0.0, 0.0, 0.0)
    if spread < 12 and light > 235:
        return (1.0, 1.0, 1.0)
    return (r / 255.0, g / 255.0, b / 255.0)


# Office letters and reports are mostly set in Calibri. Its own files (on
# Windows) or Carlito, drawn to the same widths, measure the scan's words,
# so the size read from them is the size Word draws in Calibri.
_FACE_FILES = {
    False: ("calibri.ttf", "Carlito-Regular.ttf"),
    True: ("calibrib.ttf", "Carlito-Bold.ttf"),
}
_FACES: dict[bool, tuple] = {}


def _font_folders() -> list[Path]:
    folders = [Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"]
    local = os.environ.get("LOCALAPPDATA")
    if local:
        folders.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    folders += [Path("/usr/share/fonts/truetype/crosextra"), Path("/usr/share/fonts/truetype/carlito"),
                Path("/usr/share/fonts/carlito"), Path("/Library/Fonts"), Path("/System/Library/Fonts/Supplemental")]
    return folders


def _face(bold: bool) -> tuple:
    """(measuring font, name to insert under, font file or "") for one weight."""
    if bold in _FACES:
        return _FACES[bold]
    found = ""
    for name in _FACE_FILES[bold]:
        for folder in _font_folders():
            path = folder / name
            if path.is_file():
                found = str(path)
                break
        if found:
            break
    face = None
    if found:
        try:
            face = (fitz.Font(fontfile=found), "calb" if bold else "cal", found)
        except Exception:
            face = None
    if face is None:
        base = "hebo" if bold else "helv"
        face = (fitz.Font(base), base, "")
    _FACES[bold] = face
    return face


def _words(page: fitz.Page) -> list[_Word]:
    from core.faithful import page_reading

    reading = page_reading(page, keep_unread=True, from_picture=True)
    out: list[_Word] = []
    for atom in reading.letters:
        text = (atom.text or "").strip()
        if not text:
            continue
        out.append(_Word(text, float(atom.x0), float(atom.y0), float(atom.x1), float(atom.y1), float(getattr(atom, "conf", 90.0) or 0.0)))
    return [word for word in out if not _separator(word, out)]


def _separator(word: _Word, words: list[_Word]) -> bool:
    """
    A thin stroke between two words of a line ("YOUR | TRUSTED"), read as a
    letter: one Latin letter far narrower than a letter of its height,
    touching the words either side.
    """
    if len(word.text) != 1 or not word.text.isalpha() or word.text in "IlIi" or ord(word.text) > 0x24F:
        return False
    tall = max(1.0, word.y1 - word.y0)
    if word.x1 - word.x0 >= 0.42 * tall:
        return False
    if word.conf < 90:
        return True  # a stroke, read unsure as a letter
    middle = (word.y0 + word.y1) / 2
    beside = [other for other in words if other is not word and other.y0 <= middle <= other.y1]
    left = any(-2.0 <= word.x0 - other.x1 <= 1.5 for other in beside)
    right = any(-2.0 <= other.x0 - word.x1 <= 1.5 for other in beside)
    return left and right


def worth_rebuilding(words: list[_Word]) -> tuple[bool, str]:
    """A clean printed page in Latin letters, read with confidence."""
    if len(words) < 25:
        return False, "too few words"
    arabic = sum(1 for word in words if _ARABIC.search(word.text))
    if arabic > len(words) * 0.15:
        return False, "Arabic page"
    sure = sorted(word.conf for word in words)
    if sure[len(sure) // 2] < 85:
        return False, "the reading is not sure enough"
    return True, ""


def _paper(image) -> tuple:
    import numpy as np

    sample = image[:: 4, :: 4].reshape(-1, 3)
    light = sample[sample.sum(axis=1) > 3 * 170]
    if len(light) < 100:
        return (255, 255, 255)
    return tuple(int(v) for v in np.median(light, axis=0))


def _fills(image, words: list[_Word], paper: tuple) -> list[tuple]:
    """
    Areas of one colour that are not the paper: a banner, a bar, shading.

    Word boxes are cut out first (white type on a dark bar leaves holes, which
    the closing fills again; black type on paper leaves nothing). What stays
    must be a near-rectangle at least 24 x 5 points.
    """
    import cv2
    import numpy as np

    smooth = cv2.medianBlur(image, 5)
    away = _distance(smooth, paper) > 36
    mask = away.astype(np.uint8) * 255
    for word in words:
        # Type on paper is taken out; type on a bar stays, its letters are
        # holes in the bar that the closing fills.
        ring = np.concatenate([
            _clip(smooth, word.x0 - 2, word.y0 - 2, word.x1 + 2, word.y0 - 0.5).reshape(-1, 3),
            _clip(smooth, word.x0 - 2, word.y1 + 0.5, word.x1 + 2, word.y1 + 2).reshape(-1, 3),
        ])
        if len(ring) and float((_distance(ring, paper) > 36).mean()) > 0.6:
            continue
        mask[max(0, _px(word.y0)): _px(word.y1), max(0, _px(word.x0)): _px(word.x1)] = 0
    close = cv2.getStructuringElement(cv2.MORPH_RECT, (_px(9), _px(6)))
    mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, close)
    # At least 24 pt long and 2.6 pt high: a thick rule (a footer bar) is a
    # bar too; thinner lines are the rules' business.
    opened = cv2.morphologyEx(mask, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (_px(24), _px(2.6))))
    contours, _ = cv2.findContours(opened, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    found = []
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        if w < _px(24) or h < _px(2.6):
            continue
        if cv2.contourArea(contour) < 0.85 * w * h:
            continue
        patch = smooth[y: y + h, x: x + w].reshape(-1, 3)
        colour = np.median(patch, axis=0)
        # Most of the area must be that colour (a photo is not a fill).
        if float((_distance(patch, colour) < 60).mean()) < 0.6:
            continue
        # A "fill" the colour of the paper is print closed up (a row of
        # digits), not a box: the marks take it.
        if int(_distance(colour[None, :], paper)[0]) < 24:
            continue
        # A pale "fill" with the bare paper showing through most of it is
        # a light logo or drawing, closed up: shading covers its box.
        if int(_distance(colour[None, :], paper)[0]) < 60 and float((_distance(patch, paper) > 10).mean()) < 0.8:
            continue
        found.append((x / _ZOOM, y / _ZOOM, (x + w) / _ZOOM, (y + h) / _ZOOM, tuple(int(v) for v in colour)))
    return found


def _inside(word: _Word, box: tuple, margin: float = 1.0) -> bool:
    cx, cy = (word.x0 + word.x1) / 2, (word.y0 + word.y1) / 2
    return box[0] - margin <= cx <= box[2] + margin and box[1] - margin <= cy <= box[3] + margin


def _style_words(image, words: list[_Word], fills: list[tuple], paper: tuple) -> None:
    """Colour and stroke thickness of each word, against what is behind it."""
    import cv2
    import numpy as np

    for word in words:
        patch = _clip(image, word.x0, word.y0, word.x1, word.y1)
        if patch.size == 0:
            continue
        behind = paper
        for box in fills:
            if _inside(word, box):
                behind = box[4]
                word.on_fill = True
        far = _distance(patch, behind)
        ink = far > 90
        if int(ink.sum()) < 6:
            ink = far > 50
        if int(ink.sum()) < 6:
            continue
        pixels = patch[ink]
        # The core of the strokes (the quarter farthest from the paper): the
        # edges of a letter are paper mixed in, and pull every colour to grey.
        strongest = pixels[_distance(pixels, behind) >= np.percentile(_distance(pixels, behind), 75)]
        word.color = _snap(np.median(strongest, axis=0))
        mask = ink.astype(np.uint8)
        edge = mask - cv2.erode(mask, np.ones((3, 3), np.uint8))
        edges = max(1, int(edge.sum()))
        word.stroke = 2.0 * float(mask.sum()) / edges  # pixels across one stroke


def _lines_of(words: list[_Word]) -> list[list[_Word]]:
    rows: list[list[_Word]] = []
    for word in sorted(words, key=lambda w: ((w.y0 + w.y1) / 2, w.x0)):
        if rows:
            last = rows[-1]
            top = sorted(w.y0 for w in last)[len(last) // 2]
            bottom = sorted(w.y1 for w in last)[len(last) // 2]
            # One line when the boxes share most of their height (a capital
            # word's box sits higher than a lowercase one's).
            overlap = min(bottom, word.y1) - max(top, word.y0)
            if overlap >= 0.55 * min(bottom - top, word.y1 - word.y0):
                last.append(word)
                continue
        rows.append([word])
    for row in rows:
        row.sort(key=lambda w: w.x0)
    return rows


def _size_and_weight(image, words: list[_Word], paper: tuple) -> None:
    """
    Bold from stroke thickness against the page's body text; the size from
    the width each word takes in Helvetica, the same on the whole line.
    """
    import numpy as np

    rows = _lines_of(words)
    leads: list[tuple] = []
    # Stroke thickness grows with the letter size: compare per point of height.
    ratios = [w.stroke / max(1.0, (w.y1 - w.y0) * _ZOOM) for w in words if w.stroke > 0 and len(w.text) >= 3]
    body = float(np.median(ratios)) if ratios else 0.0
    for row in rows:
        row_ratio = [w.stroke / max(1.0, (w.y1 - w.y0) * _ZOOM) for w in row if w.stroke > 0]
        for word in row:
            ratio = word.stroke / max(1.0, (word.y1 - word.y0) * _ZOOM) if word.stroke > 0 else 0.0
            word.bold = bool(body and ratio > body * 1.28)
        # A line in one weight: a short word that reads thin in a bold line
        # (or thick in a plain one) follows its neighbours.
        lead = False
        end = 0
        if len(row) >= 3:
            bold_share = sum(1 for w in row if w.bold) / len(row)
            span = _lead_span(row)
            if bold_share >= 0.7:
                for word in row:
                    word.bold = True
            elif span is not None and len(row) >= 4:
                # A bold lead-in ("Separate roles." after "1.") is judged
                # against the rest of its own line: one thin-reading word
                # does not undo it, and the words after it are plain.
                start, end = span
                lead_ratio = _mean_ratio(row[start:end])
                rest_ratio = _mean_ratio(row[end:])
                lead = bool(lead_ratio and rest_ratio and lead_ratio > rest_ratio * 1.15
                            and any(w.bold for w in row[start:end]))
                leads.append((row, span, lead))
                _set_lead(row, span, lead)
            elif bold_share <= 0.2 and row_ratio:
                for word in row:
                    word.bold = False
            elif len(row) >= 4 and row_ratio:
                # A photographed page is lit unevenly: a word is bold only
                # when it stands out from its own line too.
                middle = float(np.median(row_ratio))
                for word in row:
                    ratio = word.stroke / max(1.0, (word.y1 - word.y0) * _ZOOM) if word.stroke > 0 else 0.0
                    word.bold = word.bold and ratio > middle * 1.25
        _short_words_follow(row)
        # A bold heading is printed in one colour: words the scan shows a
        # shade darker or lighter take the line's colour.
        if len(row) >= 2 and sum(1 for w in row if w.bold) >= 0.7 * len(row):
            def near(a, b):
                return sum((x - y) ** 2 for x, y in zip(a, b)) ** 0.5 < 0.3

            painted = [w for w in row if w.color != (0.0, 0.0, 0.0)]
            best: list[_Word] = []
            for w in painted:
                group = [o for o in painted if near(o.color, w.color)]
                if sum(len(o.text) for o in group) > sum(len(o.text) for o in best):
                    best = group
            total = sum(len(w.text) for w in row) or 1
            if best and sum(len(w.text) for w in best) * 2 >= total:
                main = tuple(float(np.median([w.color[i] for w in best])) for i in range(3))
                for w in row:
                    w.color = main
        if lead:
            _set_lead(row, span, True)  # the lead-in ends at its stop
        sizes = []
        arabic_row = sum(1 for w in row if _ARABIC.search(w.text)) * 2 > len(row)
        for word in row:
            if _ARABIC.search(word.text):
                # Measured in the face it is written in, so it is written
                # at its own width (a stretched word reads back larger).
                unit = _arabic_length(word.text)
            else:
                unit = _face(word.bold)[0].text_length(word.text, fontsize=1.0)
            if unit > 0 and len(word.text) >= 3:
                sizes.append((word.x1 - word.x0) / unit)
        heights = sorted(w.y1 - w.y0 for w in row)
        tall = heights[len(heights) // 2]
        # Arabic boxes run from the tallest letter to the lowest tail: the
        # type is smaller against its box than Latin type is.
        size = float(np.median(sizes)) if sizes else tall * (0.62 if arabic_row else 0.78)
        if arabic_row:
            size = max(tall * 0.45, min(size, tall * 0.8))
        else:
            size = max(tall * 0.55, min(size, tall * 1.05))
        baseline = _baseline(image, row, paper)
        for word in row:
            word.size = size
            word.baseline = baseline
    # Type is never taller than its lines are apart: lines set close (a
    # bank's small print) read back as one line when written larger.
    _fit_line_pitch(rows)
    # A numbered list sets every item's lead-in the same way: when most of
    # them read bold, the few that read thin are bold too.
    numbered = [item for item in leads if re.fullmatch(r"[(\[]?\d{1,3}[.)]", item[0][0].text)]
    if len(numbered) >= 3 and sum(1 for item in numbered if item[2]) * 2 > len(numbered):
        for row, span, lead in numbered:
            if not lead and row[span[0]].text[:1].isupper():
                _set_lead(row, span, True)
    _snap_sizes(words)


def _fit_line_pitch(rows: list[list[_Word]]) -> None:
    """Each line's size at most its distance to the next line above or below that runs alongside it, over 1.15."""
    def middle(row):
        return sorted((w.y0 + w.y1) / 2 for w in row)[len(row) // 2]

    placed = [row for row in rows if row]
    for row in placed:
        left, right = min(w.x0 for w in row), max(w.x1 for w in row)
        base = middle(row)
        pitch = None
        for other in placed:
            if other is row:
                continue
            o_left, o_right = min(w.x0 for w in other), max(w.x1 for w in other)
            if min(right, o_right) - max(left, o_left) < 0.3 * min(right - left, o_right - o_left):
                continue  # side by side, not one above the other
            distance = abs(middle(other) - base)
            if distance > 0.5 and (pitch is None or distance < pitch):
                pitch = distance
        if pitch is None:
            continue
        cap = pitch / 1.15
        for word in row:
            word.cap = cap
            if word.size > cap:
                word.size = max(cap, word.size * 0.6)


def _lead_span(row: list[_Word]) -> tuple[int, int] | None:
    """Where a run-in heading would be: up to six words after an item number, ending at a stop."""
    start = 1 if re.fullmatch(r"[(\[]?\d{1,3}[.)]", row[0].text) else 0
    for end in range(start + 1, min(len(row), start + 6) + 1):
        if row[end - 1].text.endswith((".", ":")):
            if len(row) - end >= 2:
                return start, end
            return None
    return None


def _mean_ratio(words: list[_Word]) -> float:
    values = [w.stroke / max(1.0, (w.y1 - w.y0) * _ZOOM) for w in words if w.stroke > 0 and len(w.text) >= 3]
    if not values:
        values = [w.stroke / max(1.0, (w.y1 - w.y0) * _ZOOM) for w in words if w.stroke > 0]
    return sum(values) / len(values) if values else 0.0


def _set_lead(row: list[_Word], span: tuple[int, int], bold: bool) -> None:
    start, end = span
    for index, word in enumerate(row):
        word.bold = bold and (start <= index < end or (index == 0 and start == 1))


def _short_words_follow(row: list[_Word]) -> None:
    """
    "of", "TO", "&": too few pixels to judge their colour or weight alone.
    A word of three letters or less takes them from the nearest longer word
    on its line, when that word is close (the same run of type).
    """
    longer = [w for w in row if len(w.text) > 3]
    if not longer:
        return
    for word in row:
        if len(word.text) > 3:
            continue
        near = min(longer, key=lambda w: min(abs(w.x0 - word.x1), abs(word.x0 - w.x1)))
        gap = min(abs(near.x0 - word.x1), abs(word.x0 - near.x1))
        if gap <= (word.y1 - word.y0) * 2.5:
            word.color = near.color
            word.bold = near.bold


def _snap_sizes(words: list[_Word]) -> None:
    """
    Sizes measured per line wander by a few tenths; a page uses a handful of
    sizes. Each line takes the most used size within 12% of its own.
    """
    from collections import Counter

    counts = Counter(round(w.size * 2) / 2 for w in words)
    common = [size for size, n in counts.most_common() if n >= 8]
    for word in words:
        near = [size for size in common if abs(size - word.size) <= word.size * 0.12 and not (word.cap and size > word.cap)]
        if near:
            word.size = max(near, key=lambda size: counts[size])
        else:
            word.size = round(word.size * 2) / 2


def _runs(words: list[_Word], rules: list[tuple] = ()) -> list[list[_Word]]:
    """
    Words written as one string: the same line, colour, weight and size, and
    no wider gap between them than a few spaces. A column gap (a table's
    label and its value) starts a new run, so the columns stay apart.
    """
    out: list[list[_Word]] = []
    rows = _lines_of(words)
    starts = _column_starts(rows)
    for row in rows:
        current: list[_Word] = []
        for word in row:
            if current:
                last = current[-1]
                gap = word.x0 - last.x1
                same = (word.bold == last.bold and word.color == last.color and word.size == last.size)
                middle = (word.y0 + word.y1) / 2
                # A table's column rule between the two words splits them.
                walled = any(
                    abs(x0 - x1) < 0.5 and last.x1 - 1 <= x0 <= word.x0 + 1
                    and min(y0, y1) <= middle <= max(y0, y1)
                    for x0, y0, x1, y1, _thick, _colour in rules
                )
                # A cell's text starts where the column's other cells start.
                column = gap > word.size * 0.2 and any(abs(word.x0 - x) <= 2.0 for x in starts)
                if not same or walled or column or gap > word.size * 1.2:
                    out.append(current)
                    current = []
            current.append(word)
        if current:
            out.append(current)
    return out


def _column_starts(rows: list[list[_Word]]) -> list[float]:
    """
    Left edges where the text of a table's column starts on many rows.

    A table drawn without column lines keeps its columns only by where each
    cell's text begins; a wide gap on some rows shows the column, and the
    rows with a narrow gap are cut at the same place.
    """
    seen: dict[int, set[int]] = {}
    for index, row in enumerate(rows):
        for before, word in zip(row, row[1:]):
            if word.x0 - before.x1 > word.size * 1.2:
                seen.setdefault(round(word.x0 / 2.0), set()).add(index)
    starts = []
    for key in sorted(seen):
        near = set().union(*(seen.get(k, set()) for k in (key - 1, key, key + 1)))
        if len(near) >= 4 and not any(abs(key * 2.0 - x) <= 2.0 for x in starts):
            starts.append(key * 2.0)
    return starts


def _baseline(image, row: list[_Word], paper: tuple) -> float:
    """The row of pixels the letters sit on (descenders hang below it)."""
    import numpy as np

    top = min(w.y0 for w in row)
    bottom = max(w.y1 for w in row)
    band = _clip(image, min(w.x0 for w in row), top, max(w.x1 for w in row), bottom)
    if band.size == 0:
        return bottom - (bottom - top) * 0.22
    # The ground is what most of the band shows (paper, or a bar's colour).
    # Its edge rows are no sample: in small print set close they hold the
    # next lines' letters.
    behind = tuple(int(v) for v in np.median(band.reshape(-1, 3), axis=0))
    ink = (_distance(band, behind) > 90).sum(axis=1)
    if ink.max() <= 0:
        return bottom - (bottom - top) * 0.22
    # Down from the line's densest rows to where the ink falls away: the
    # tall letters of the next line, set close, may reach into the band's
    # foot and are not this line's.
    peak = int(np.argmax(ink))
    below = np.where(ink[peak:] < ink.max() * 0.3)[0]
    if len(below):
        return top + (peak + int(below[0])) / _ZOOM
    return top + len(ink) / _ZOOM


def _rules(image, words: list[_Word], fills: list[tuple], paper: tuple) -> list[tuple]:
    """Long thin lines (table rules, an underline, a footer rule), across and down."""
    import cv2
    import numpy as np

    # Faint rules count: a table's grid is often a light tint (236,242,240 on
    # white). Only long runs survive the opening, so specks do not.
    ink = (_distance(image, paper) > 10).astype(np.uint8) * 255
    for word in words:
        ink[max(0, _px(word.y0)): _px(word.y1), max(0, _px(word.x0)): _px(word.x1)] = 0
    for box in fills:
        ink[max(0, _px(box[1]) - 2): _px(box[3]) + 2, max(0, _px(box[0]) - 2): _px(box[2]) + 2] = 0
    found = []
    for across, kernel in ((True, (_px(36), 1)), (False, (1, _px(36)))):
        lines = cv2.morphologyEx(ink, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, kernel))
        contours, _ = cv2.findContours(lines, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        for contour in contours:
            x, y, w, h = cv2.boundingRect(contour)
            thick = h if across else w
            if (not across and (x < _px(8) or x + w > image.shape[1] - _px(8))) or (
                across and (y < _px(8) or y + h > image.shape[0] - _px(8))
            ):
                continue  # the scan's own edge
            if thick > _px(2.6):
                # A bar, not a line: the fills take bars. A thin line can
                # look thick too: a blurred picture puts a halo round it, or
                # a tinted box touches it. Its dark core, the rows (columns)
                # that carry ink most of the way along, is the line.
                for part in _line_cores(image, lines, paper, x, y, w, h, across):
                    found.append(part)
                ink[y: y + h, x: x + w][lines[y: y + h, x: x + w] > 0] = 0
                continue
            # Letters set tight (a bold word the reader missed) leave runs
            # as long as a rule; a rule has paper on at least one side.
            pad = _px(1.5)
            if across:
                before = image[max(0, y - pad): y, x: x + w]
                after = image[y + h: y + h + pad, x: x + w]
            else:
                before = image[y: y + h, max(0, x - pad): x]
                after = image[y: y + h, x + w: x + w + pad]
            if across and w < _px(100) and before.size and after.size and min(
                float((_distance(before, paper) > 60).mean()), float((_distance(after, paper) > 60).mean())
            ) > 0.45:
                continue
            pixels = image[y: y + h, x: x + w][lines[y: y + h, x: x + w] > 0]
            if len(pixels):
                core = pixels[_distance(pixels, paper) >= np.percentile(_distance(pixels, paper), 50)]
                rgb = np.median(core, axis=0)
                # A light rule stays light: snapping it to white would hide it.
                colour = _snap(rgb) if _distance(rgb[None, :], paper)[0] > 120 else tuple(float(v) / 255 for v in rgb)
            else:
                colour = (0, 0, 0)
            width_pt = max(0.5, thick / _ZOOM)
            if across:
                middle = (y + h / 2) / _ZOOM
                found.append((x / _ZOOM, middle, (x + w) / _ZOOM, middle, width_pt, colour))
            else:
                middle = (x + w / 2) / _ZOOM
                found.append((middle, y / _ZOOM, middle, (y + h) / _ZOOM, width_pt, colour))
            ink[y: y + h, x: x + w][lines[y: y + h, x: x + w] > 0] = 0
    return found


def _line_cores(image, lines, paper: tuple, x: int, y: int, w: int, h: int, across: bool) -> list[tuple]:
    """The thin lines inside a thick run of ink: rows (or columns) dark most of the way along."""
    import numpy as np

    region = image[y: y + h, x: x + w]
    strong = _distance(region, paper) > 60
    cover = strong.mean(axis=1) if across else strong.mean(axis=0)
    out = []
    index = 0
    count = len(cover)
    while index < count:
        if cover[index] < 0.6:
            index += 1
            continue
        start = index
        while index < count and cover[index] >= 0.6:
            index += 1
        if index - start > _px(2.6):
            continue  # a real bar
        band = region[start:index] if across else region[:, start:index]
        mask = strong[start:index] if across else strong[:, start:index]
        pixels = band[mask]
        rgb = np.median(pixels, axis=0) if len(pixels) else np.array(paper)
        colour = _snap(rgb) if _distance(rgb[None, :], paper)[0] > 120 else tuple(float(v) / 255 for v in rgb)
        thick = max(0.5, (index - start) / _ZOOM)
        middle = ((y if across else x) + (start + index) / 2) / _ZOOM
        if across:
            out.append((x / _ZOOM, middle, (x + w) / _ZOOM, middle, thick, colour))
        else:
            out.append((middle, y / _ZOOM, middle, (y + h) / _ZOOM, thick, colour))
    return out


def _gathered(boxes: list[tuple], rules: list[tuple], fills: list[tuple]) -> list[tuple]:
    """
    Pieces of one mark on the paper join: a signature's strokes, broken where
    a word or a stroke was taken out, are one picture again. A straight
    stroke inside it (a signature's underline, read as a rule) joins it too,
    and is no longer drawn as a line.
    """
    def on_fill(box):
        # On a bar, give or take the blur of its edge in the scan.
        x, y, w, h = box
        edge = max(3, _px(2.5))
        return any(_px(f[0]) - edge <= x and _px(f[1]) - edge <= y and x + w <= _px(f[2]) + edge and y + h <= _px(f[3]) + edge for f in fills)

    def overlap(box, fill):
        x, y, w, h = box
        ix = max(0, min(x + w, _px(fill[2])) - max(x, _px(fill[0])))
        iy = max(0, min(y + h, _px(fill[3])) - max(y, _px(fill[1])))
        return ix * iy

    def over_fill(span, a, b):
        # Two pieces either side of a coloured bar are not one mark.
        for fill in fills:
            area = max(1, (_px(fill[2]) - _px(fill[0])) * (_px(fill[3]) - _px(fill[1])))
            if overlap(span, fill) > 0.1 * area and overlap(a, fill) <= 0.1 * area and overlap(b, fill) <= 0.1 * area:
                return True
        return False

    reach = _px(12)
    # A long thin piece is a line or a bar's edge, not part of a signature.
    lines = [box for box in boxes if min(box[2], box[3]) < _px(10) and max(box[2], box[3]) > 8 * min(box[2], box[3])]
    groups = [[box] for box in boxes if box not in lines]
    merged = True
    while merged:
        merged = False
        for i in range(len(groups)):
            for j in range(i + 1, len(groups)):
                a, b = _span(groups[i]), _span(groups[j])
                if on_fill(a) or on_fill(b):
                    continue
                gap_x = max(b[0] - (a[0] + a[2]), a[0] - (b[0] + b[2]))
                gap_y = max(b[1] - (a[1] + a[3]), a[1] - (b[1] + b[3]))
                if gap_x <= reach and gap_y <= reach and not over_fill(_span(groups[i] + groups[j]), a, b):
                    groups[i] += groups.pop(j)
                    merged = True
                    break
            if merged:
                break
    out = []
    for group in groups:
        x, y, w, h = _span(group)
        if len(group) >= 2 and not on_fill((x, y, w, h)):
            pad = _px(10)
            for rule in list(rules):
                rx0, ry0, rx1, ry1 = (_px(v) for v in rule[:4])
                if (x - pad <= min(rx0, rx1) and max(rx0, rx1) <= x + w + pad
                        and y - pad <= min(ry0, ry1) and max(ry0, ry1) <= y + h + pad):
                    rules.remove(rule)
                    x0, y0 = min(x, rx0, rx1), min(y, ry0, ry1)
                    x1, y1 = max(x + w, rx0, rx1), max(y + h, ry0, ry1)
                    x, y, w, h = x0, y0, x1 - x0, y1 - y0
        out.append((x, y, w, h))
    return out + lines


def _fill_shading(box: tuple, fills: list[tuple], image=None, away=None) -> bool:
    """
    A piece that is most of a fill, and within it: the fill's own shading.
    An emblem on the fill (a white palm on a green square) stands right off
    its colour and is no shading.
    """
    import numpy as np

    x, y, w, h = box
    pad = _px(3)
    for fill in fills:
        fx0, fy0, fx1, fy1 = (_px(v) for v in fill[:4])
        if fx0 - pad <= x and fy0 - pad <= y and x + w <= fx1 + pad and y + h <= fy1 + pad:
            if w * h > 0.4 * (fx1 - fx0) * (fy1 - fy0):
                if image is not None and away is not None:
                    ink = image[y: y + h, x: x + w][away[y: y + h, x: x + w] > 0]
                    if len(ink) and float(np.median(_distance(ink, fill[4]))) >= 240:
                        continue
                return True
    return False


def _span(boxes: list[tuple]) -> tuple:
    x0 = min(b[0] for b in boxes)
    y0 = min(b[1] for b in boxes)
    x1 = max(b[0] + b[2] for b in boxes)
    y1 = max(b[1] + b[3] for b in boxes)
    return (x0, y0, x1 - x0, y1 - y0)


def _row_lines(across: list[tuple], fills: list[tuple] = (), down: list[tuple] = ()) -> list[tuple]:
    """
    The row lines of a table drawn without column lines, faint in the scan
    and broken into pieces where it was lightest. Three or more lines, one
    under another, inside the table's frame are such rows: each is drawn
    whole, so the table reads as a table. The frame is the width of two
    lines that run whole, or of the coloured header bar over the rows.
    """
    rows: list[list[tuple]] = []
    for rule in sorted(across, key=lambda r: r[1]):
        if rows and abs(rule[1] - rows[-1][-1][1]) <= 2.0:
            rows[-1].append(rule)
        else:
            rows.append([rule])
    frames: list[tuple[float, float, float]] = []
    whole = [(min(r[0] for r in p), max(r[2] for r in p)) for p in rows]
    whole = [(x0, x1) for x0, x1 in whole if x1 - x0 >= 200]
    if len(whole) >= 2:
        left = min(x0 for x0, _x1 in whole)
        right = max(x1 for _x0, x1 in whole)
        if sum(1 for x0, x1 in whole if x0 <= left + 6 and x1 >= right - 6) >= 2:
            frames.append((left, right, -1.0))
    # The bar's width only where no two lines give the frame already, and
    # no column line comes down from the bar (a drawn grid reads as one).
    for fill in fills if not frames else []:
        if fill[2] - fill[0] >= 200 and fill[3] - fill[1] >= 8:
            if any(fill[0] + 4 < v[0] < fill[2] - 4 and abs(min(v[1], v[3]) - fill[3]) <= 4.0 for v in down):
                continue
            frames.append((float(fill[0]), float(fill[2]), float(fill[3])))
    done: set[int] = set()
    out = list(across)
    for left, right, top in frames:
        # Row lines inside the frame, a tenth of its width or more in
        # pieces; under a header bar, the rows that follow it closely.
        table = []
        last = top
        for index, pieces in enumerate(rows):
            if index in done:
                continue
            start, end = min(r[0] for r in pieces), max(r[2] for r in pieces)
            covered = sum(r[2] - r[0] for r in pieces)
            y = pieces[0][1]
            if top >= 0:
                if y <= top - 2.0:
                    continue
                if y - last > 80.0:
                    break
                # A row of the bar's table lines up with the bar's edge; a
                # grid of its own under it (narrower, boxed) is left alone.
                if start > left + 8 and end < right - 8:
                    continue
            if start >= left - 6 and end <= right + 6 and covered >= 0.1 * (right - left):
                table.append((index, pieces))
                last = y
        if len(table) < 3:
            continue
        for index, pieces in table:
            done.add(index)
            out = [r for r in out if r not in pieces]
            y = sum(r[1] * (r[2] - r[0]) for r in pieces) / max(1.0, sum(r[2] - r[0] for r in pieces))
            thick = max(r[4] for r in pieces)
            out.append((left, y, right, y, thick, pieces[0][5]))
    return out


def _row_table_cells(rules: list[tuple], words: list[_Word]) -> list[tuple]:
    """
    A table drawn with a line under each row and no column lines: its row
    lines are drawn as Word draws such a table, a piece per cell with a dot
    of line at each column edge, so the table is read back as one, its
    columns where the words leave a clear gap down every row.
    """
    across = [r for r in rules if abs(r[1] - r[3]) < 0.5 and r[2] - r[0] >= 200]
    groups: dict[tuple, list[tuple]] = {}
    for rule in across:
        key = next((k for k in groups if abs(k[0] - rule[0]) <= 1.5 and abs(k[1] - rule[2]) <= 1.5), (rule[0], rule[2]))
        groups.setdefault(key, []).append(rule)
    out = list(rules)
    for (left, right), lines in groups.items():
        if len(lines) < 3:
            continue
        lines.sort(key=lambda r: r[1])
        top, bottom = lines[0][1] - 24.0, lines[-1][1]
        inside = [w for w in words if left - 2 <= w.x0 and w.x1 <= right + 2 and top <= (w.y0 + w.y1) / 2 <= bottom]
        if len(inside) < 8:
            continue
        busy = [False] * (int(right - left) + 2)
        for word in inside:
            for x in range(max(0, int(word.x0 - left)), min(len(busy), int(word.x1 - left) + 1)):
                busy[x] = True
        edges, start = [], None
        for x, used in enumerate(busy):
            if not used and start is None:
                start = x
            elif used and start is not None:
                if x - start >= 6 and start > 0:
                    edges.append(left + (start + x) / 2.0)
                start = None
        if len(edges) < 2:
            continue
        for rule in lines:
            out.remove(rule)
            _l, y, _r, _y, thick, colour = rule
            cuts = [left] + edges + [right]
            for a, b in zip(cuts, cuts[1:]):
                a0 = a + (0.4 if a != left else 0.0)
                b0 = b - (0.4 if b != right else 0.0)
                out.append((a0, y, b0, y, thick, colour))
            for edge in edges:
                out.append((edge - 0.4, y, edge + 0.4, y, thick, colour))
    return out


def _tidy_rules(rules: list[tuple], fills: list[tuple] = (), words: list = ()) -> list[tuple]:
    """
    A scanned grid's lines, straightened: pieces of one line (broken where
    the scan is faint or tilts a little) join, lines of one column share one
    x, and a line's ends meet the lines across them, so the grid reads as a
    table.
    """
    across = [r for r in rules if abs(r[1] - r[3]) < 0.5]
    down = [r for r in rules if abs(r[0] - r[2]) < 0.5 and r not in across]

    def joined(lines, key, lo, hi, make):
        lines = sorted(lines, key=lambda r: r[key])
        groups: list[list[tuple]] = []
        for rule in lines:
            if groups and abs(rule[key] - groups[-1][-1][key]) <= 3.0:
                groups[-1].append(rule)
            else:
                groups.append([rule])
        out = []
        for group in groups:
            total = sum(r[hi] - r[lo] for r in group) or 1.0
            at = sum(r[key] * (r[hi] - r[lo]) for r in group) / total
            pieces = sorted(group, key=lambda r: r[lo])
            start, end, thick, colour = pieces[0][lo], pieces[0][hi], pieces[0][4], pieces[0][5]
            for rule in pieces[1:]:
                if rule[lo] <= end + 14.0:
                    end = max(end, rule[hi])
                    thick = max(thick, rule[4])
                else:
                    out.append(make(at, start, end, thick, colour))
                    start, end, thick, colour = rule[lo], rule[hi], rule[4], rule[5]
            out.append(make(at, start, end, thick, colour))
        return out

    across = joined(across, 1, 0, 2, lambda y, a, b, t, c: (a, y, b, y, t, c))
    down = joined(down, 0, 1, 3, lambda x, a, b, t, c: (x, a, x, b, t, c))
    across = _row_lines(across, fills, down)

    def snap(value, targets):
        near = [t for t in targets if abs(t - value) <= 5.0]
        return min(near, key=lambda t: abs(t - value)) if near else value

    columns = [r[0] for r in down]
    rows = [r[1] for r in across]
    across = [(snap(r[0], columns), r[1], snap(r[2], columns), r[3], r[4], r[5]) for r in across]
    down = [(r[0], snap(r[1], rows), r[2], snap(r[3], rows), r[4], r[5]) for r in down]

    # A faint stretch the scan lost: a column line runs on through the next
    # row lines that cross it, and a row line reaches the column line by it.
    def extend_down(rule):
        x, top, _x, bottom, thick, colour = rule
        # No further than the grid's own frame: the longest column line
        # beside it.
        frame = [v for v in down if v is not rule and v[1] <= bottom and v[3] >= top]
        lowest = max((v[3] for v in frame), default=bottom)
        highest = min((v[1] for v in frame), default=top)
        crossing = sorted(h[1] for h in across if h[0] - 2 <= x <= h[2] + 2)
        for y in crossing:
            if bottom < y - 0.5 and y - bottom <= 60.0 and y <= lowest + 3.0:
                bottom = y
        for y in reversed(crossing):
            if y < top - 0.5 and top - y <= 60.0 and y >= highest - 3.0:
                top = y
        return (x, top, x, bottom, thick, colour)

    down = [extend_down(r) for r in down]

    # A column line in a table whose rows were drawn whole (above) runs
    # from its first row to its last, up to the header bar over it: the
    # scan kept it only where it was darkest.
    frames: dict[tuple, list[float]] = {}
    for r in across:
        key = next((k for k in frames if abs(k[0] - r[0]) <= 1.0 and abs(k[1] - r[2]) <= 1.0), (r[0], r[2]))
        frames.setdefault(key, []).append(r[1])

    def through_rows(rule):
        x, top, _x, bottom, thick, colour = rule
        for (left, right), ys in frames.items():
            if len(ys) < 3 or not left + 4 < x < right - 4:
                continue
            # A boxed grid (lines down both its sides) is closed already.
            if any(abs(v[0] - left) <= 4 for v in down) and any(abs(v[0] - right) <= 4 for v in down):
                continue
            # Only the rows of its own table: rows close under each other,
            # not the next table further down the page.
            ys = sorted(ys)
            runs = [[ys[0]]]
            for y in ys[1:]:
                if y - runs[-1][-1] <= 60.0:
                    runs[-1].append(y)
                else:
                    runs.append([y])
            own = [run for run in runs if len(run) >= 3 and not (bottom < run[0] - 2 or top > run[-1] + 2)]
            if not own:
                continue
            first, last = own[0][0], own[-1][-1]
            bar = [f for f in fills if f[0] <= left + 6 and f[2] >= right - 6 and 0 <= first - f[3] <= 40]
            start = max(f[3] for f in bar) if bar else first
            return (x, min(top, start), x, max(bottom, last), thick, colour)
        return rule

    down = [through_rows(r) for r in down]

    # A column line that stops at a coloured header bar runs on through it:
    # the bar's own white gaps were the column lines there.
    def through_bar(rule):
        x, top, _x, bottom, thick, colour = rule
        for fill in fills:
            if fill[0] + 2 < x < fill[2] - 2 and abs(top - fill[3]) <= 4.0:
                # Not through a title bar whose words run across it.
                on_bar = [w for w in words if fill[1] <= (w.y0 + w.y1) / 2 <= fill[3]]
                if any(w.x0 + 1 < x < w.x1 - 1 for w in on_bar) or any(
                    a.x1 <= x <= b.x0 and b.x0 - a.x1 < 20 and abs(a.y1 - b.y1) < 3 for a in on_bar for b in on_bar
                ):
                    continue
                top = fill[1]
        return (x, top, x, bottom, thick, colour)

    down = [through_bar(r) for r in down]

    def extend_across(rule):
        left, y, right, _y, thick, colour = rule
        crossing = sorted(v[0] for v in down if v[1] - 2 <= y <= v[3] + 2)
        for x in crossing:
            if right < x - 0.5 and x - right <= 50.0:
                right = x
                break
        for x in reversed(crossing):
            if x < left - 0.5 and left - x <= 50.0:
                left = x
                break
        return (left, y, right, y, thick, colour)

    across = [extend_across(r) for r in across]
    return across + down


def _marks(image, words: list[_Word], fills: list[tuple], rules: list[tuple], paper: tuple) -> list[tuple]:
    """
    Ink that is no word, fill or line: a logo, a signature, a stamp.

    On paper the mark is cut out with a clear background; on a fill it keeps
    the fill around it, so a white logo on a dark banner stays visible.
    """
    import cv2
    import numpy as np

    height, width = image.shape[:2]
    away = np.zeros((height, width), np.uint8)
    smooth = cv2.medianBlur(image, 3)
    away[_distance(smooth, paper) > 80] = 255
    for box in fills:
        x0, y0, x1, y1 = _px(box[0]), _px(box[1]), _px(box[2]), _px(box[3])
        region = smooth[y0:y1, x0:x1]
        away[y0:y1, x0:x1] = np.where(_distance(region, box[4]) > 90, 255, 0).astype(np.uint8)
        # The fill's own edge, inside and just outside (a scan blurs it), is
        # not a mark; left in, it rings the fill and takes the fill along.
        ring = _px(2)
        ox0, oy0 = max(0, x0 - ring), max(0, y0 - ring)
        ox1, oy1 = min(width, x1 + ring), min(height, y1 + ring)
        away[oy0:y0 + 3, ox0:ox1] = 0
        away[max(oy0, y1 - 3):oy1, ox0:ox1] = 0
        away[oy0:oy1, ox0:x0 + 3] = 0
        away[oy0:oy1, max(ox0, x1 - 3):ox1] = 0
    for word in words:
        away[max(0, _px(word.y0) - 2): _px(word.y1) + 2, max(0, _px(word.x0) - 2): _px(word.x1) + 2] = 0
    for x0, y0, x1, y1, thick, _colour in rules:
        pad = thick + 1.5
        away[max(0, _px(min(y0, y1) - pad)): _px(max(y0, y1) + pad), max(0, _px(min(x0, x1) - pad)): _px(max(x0, x1) + pad)] = 0
    # Dust (a dot or two of toner) would join a mark to whatever is near it.
    count, labels, stats, _ = cv2.connectedComponentsWithStats(away)
    for index in range(1, count):
        x, y, w, h, area = stats[index]
        if w <= _px(2.5) and h <= _px(2.5) and area <= _px(1.5) * _px(1.5) * 2:
            away[labels == index] = 0
    # Pieces of one mark (the strokes of a signature, a logo's parts) join.
    joined = cv2.dilate(away, cv2.getStructuringElement(cv2.MORPH_RECT, (_px(5), _px(5))))
    count, labels, stats, _ = cv2.connectedComponentsWithStats(joined)
    boxes = [tuple(int(v) for v in stats[index][:4]) for index in range(1, count)
             if not (stats[index][2] < _px(7) and stats[index][3] < _px(7))]  # specks out
    boxes = [box for box in boxes if not _fill_shading(box, fills, image, away)]
    boxes = _gathered(boxes, rules, fills)
    found = []
    for x, y, w, h in boxes:
        if min(w, h) < _px(10) and max(w, h) > 8 * min(w, h):
            # A long thin stripe (a coloured rule under a masthead) is drawn
            # as a bar of its colour, not pasted as a picture.
            core = away[y: y + h, x: x + w] > 0
            rows = np.where(core.any(axis=1))[0]
            cols = np.where(core.any(axis=0))[0]
            if len(rows) and len(cols):
                pixels = image[y: y + h, x: x + w][core]
                colour = tuple(int(v) for v in np.median(pixels, axis=0))
                fills.append(((x + cols[0]) / _ZOOM, (y + rows[0]) / _ZOOM, (x + cols[-1] + 1) / _ZOOM, (y + rows[-1] + 1) / _ZOOM, colour))
            continue
        ink_area = int((away[y: y + h, x: x + w] > 0).sum())
        if ink_area < _px(2) * _px(2) * 3:
            continue
        # Skip a scanner's shadow along the page edge.
        if (x <= 2 or y <= 2 or x + w >= width - 2 or y + h >= height - 2) and min(w, h) < _px(6):
            continue
        box = (x / _ZOOM, y / _ZOOM, (x + w) / _ZOOM, (y + h) / _ZOOM)
        # On a fill, give or take the blur of its edge in the scan.
        host = next((fill for fill in fills if fill[0] - 3 <= box[0] and fill[1] - 3 <= box[1] and box[2] <= fill[2] + 3 and box[3] <= fill[3] + 3), None)
        if host is not None and (box[2] - box[0]) * (box[3] - box[1]) > 0.4 * (host[2] - host[0]) * (host[3] - host[1]):
            # The fill's own shading (a printed gradient, scan noise) is
            # near its colour; an emblem on it (a white palm on a green
            # square) stands right off it and is kept.
            ink = image[y: y + h, x: x + w][away[y: y + h, x: x + w] > 0]
            if not len(ink) or float(np.median(_distance(ink, host[4]))) < 240:
                continue
            # Words inside it: the bar's own texture (a gradient, a gold
            # edge) around its type, which is written as words already.
            within = sum(1 for word in words if box[0] <= (word.x0 + word.x1) / 2 <= box[2] and box[1] <= (word.y0 + word.y1) / 2 <= box[3])
            if within >= 2:
                continue
        if host is not None:
            # The paper at a corner of the bar's box (the scanned bar's edge
            # is not quite straight), or ink of the bar's own colour: no
            # mark on it.
            ink = image[y: y + h, x: x + w][away[y: y + h, x: x + w] > 0]
            if not len(ink) or float(np.median(_distance(ink, paper))) < 60 or float(np.median(_distance(ink, host[4]))) < 60:
                continue
            # Specks scattered over a box of the bar (its blurred edge, the
            # scan's grain): a logo or a sign on a bar is solid ink.
            if len(ink) < 0.04 * w * h:
                continue
        if min(box[2] - box[0], box[3] - box[1]) < 2.0:
            continue  # a sliver along an edge
        # Leftover edges of letters (a word box a little too small) join into
        # a "mark" over the words: a mark mostly covered by words is type.
        covered = 0.0
        for word in words:
            ix = max(0.0, min(word.x1, box[2]) - max(word.x0, box[0]))
            iy = max(0.0, min(word.y1, box[3]) - max(word.y0, box[1]))
            covered += ix * iy
        if covered > 0.3 * (box[2] - box[0]) * (box[3] - box[1]):
            continue
        patch = image[y: y + h, x: x + w].copy()
        # Words inside the mark's box are written as text: not in the picture too.
        for word in words:
            if word.x1 < box[0] or word.x0 > box[2] or word.y1 < box[1] or word.y0 > box[3]:
                continue
            wx0, wy0 = max(0, _px(word.x0) - 2 - x), max(0, _px(word.y0) - 2 - y)
            wx1, wy1 = min(w, _px(word.x1) + 2 - x), min(h, _px(word.y1) + 2 - y)
            if wx1 > wx0 and wy1 > wy0:
                patch[wy0:wy1, wx0:wx1] = paper
        if host is not None:
            for word in words:
                if word.x1 < box[0] or word.x0 > box[2] or word.y1 < box[1] or word.y0 > box[3]:
                    continue
                wx0, wy0 = max(0, _px(word.x0) - 2 - x), max(0, _px(word.y0) - 2 - y)
                wx1, wy1 = min(w, _px(word.x1) + 2 - x), min(h, _px(word.y1) + 2 - y)
                if wx1 > wx0 and wy1 > wy0:
                    patch[wy0:wy1, wx0:wx1] = host[4]
            png = _png(patch, None)
        else:
            alpha = np.clip((_distance(patch, paper) - 40) * 3, 0, 255).astype(np.uint8)
            png = _png(patch, alpha)
        found.append((box, png))
    return found


def _png(rgb, alpha) -> bytes:
    import cv2
    import numpy as np

    bgr = cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)
    if alpha is not None:
        bgr = np.dstack([bgr, alpha])
    ok, data = cv2.imencode(".png", bgr)
    return data.tobytes() if ok else b""


def _read_missed(page: fitz.Page, words: list[_Word], marks: list[tuple]) -> list[tuple]:
    """
    Marks that are words the reader passed over: "(v11)," in a line of
    print, with brackets and digits it did not take for a word. A mark of
    the line's height, on a line beside its words, is read again on its own
    and enlarged; read as a word, it joins the line in its neighbours'
    style, and the line is no longer cut in two by a picture.
    """
    try:
        from core import paddle_ocr
    except Exception:
        return marks
    if not words or not marks:
        return marks
    kept = []
    for box, png in marks:
        x0, y0, x1, y1 = box
        tall = y1 - y0
        middle = (y0 + y1) / 2.0
        row = [word for word in words if word.y0 <= middle <= word.y1 and 0.6 * (word.y1 - word.y0) <= tall <= 1.6 * (word.y1 - word.y0)]
        near = [word for word in row if min(abs(word.x0 - x1), abs(x0 - word.x1)) <= 2.5 * tall]
        if not near or x1 - x0 > 12 * tall:
            kept.append((box, png))
            continue
        try:
            clip = fitz.Rect(x0 - 1.5, y0 - 1.5, x1 + 1.5, y1 + 1.5) & page.rect
            found = paddle_ocr.read_either(page.get_pixmap(matrix=fitz.Matrix(5.0, 5.0), clip=clip, alpha=False).tobytes("png")) or []
        except Exception:
            found = []
        text = " ".join(item.text for item in sorted(found, key=lambda item: item.x0)).strip()
        score = min((item.score for item in found), default=0.0)
        # A sign on its own ("&", "%") only when it is read for sure.
        letters = sum(1 for char in text if char.isalnum())
        if not text or score < 60 or (letters < 1 and (score < 95 or len(text) > 2)):
            kept.append((box, png))
            continue
        model = min(near, key=lambda word: min(abs(word.x0 - x1), abs(x0 - word.x1)))
        words.append(_Word(text, x0, model.y0, x1, model.y1, score, model.color, model.stroke, model.bold,
                           model.size, model.baseline, model.on_fill, model.cap))
    return kept


def rebuild_page(page: fitz.Page) -> Rebuilt | None:
    """The scanned page as a text page, or None when it should keep the plain reading."""
    words = _words(page)
    ok, why = worth_rebuilding(words)
    if not ok:
        return None
    image = _picture(page)
    paper = _paper(image)
    fills = _fills(image, words, paper)
    _style_words(image, words, fills, paper)
    _size_and_weight(image, words, paper)
    rules = _rules(image, words, fills, paper)
    marks = _marks(image, words, fills, rules, paper)
    marks = _read_missed(page, words, marks)
    rules = _tidy_rules(rules, fills, words)
    rules = _row_table_cells(rules, words)

    document = fitz.open()
    # Read back as a page rebuilt from a scan: every word on it is ours.
    document._pdf_tool_rebuilt = True
    out = document.new_page(width=page.rect.width, height=page.rect.height)
    for x0, y0, x1, y1, colour in fills:
        out.draw_rect(fitz.Rect(x0, y0, x1, y1), color=None, fill=_snap_fill(colour), overlay=True)
    for x0, y0, x1, y1, thick, colour in rules:
        out.draw_line(fitz.Point(x0, y0), fitz.Point(x1, y1), color=colour, width=thick)
    for box, png in marks:
        if png:
            out.insert_image(fitz.Rect(box), stream=png, keep_proportion=False, overlay=True)
    runs = _runs(words, rules)
    placed: set[str] = set()
    for run in runs:
        first = run[0]
        text = " ".join(word.text for word in run)
        measure, font, fontfile = _face(first.bold)
        if fontfile and font not in placed:
            out.insert_font(fontname=font, fontfile=fontfile)
            placed.add(font)
        natural = measure.text_length(text, fontsize=first.size)
        if natural <= 0:
            continue
        # The run keeps the width it had on the scan; the stretch is small
        # because the size came from those same widths. Text further along
        # the line ("December" then "14th") keeps a clear word gap before
        # it, so the two are read back as two words.
        room = run[-1].x1 - first.x0
        middle = (first.y0 + first.y1) / 2
        following = [other[0].x0 for other in runs
                     if other is not run and other[0].x0 >= run[-1].x1 - 1 and other[0].y0 <= middle <= other[0].y1]
        if following:
            room = min(room, min(following) - first.x0 - 0.45 * first.size)
        stretch = max(0.6, min(1.3, room / natural))
        origin = fitz.Point(first.x0, first.baseline)
        try:
            out.insert_text(origin, text, fontname=font, fontsize=first.size, color=first.color,
                            morph=(origin, fitz.Matrix(stretch, 1.0)))
        except Exception:
            continue
    return Rebuilt(document, out, len(words), len(fills), len(rules), len(marks))


# ---------------------------------------------------------------------------
# A form, certificate or letter printed as one picture, with the filled-in
# values typed over it.
#
# The printed words are read from the picture; the typed values are taken
# from the text layer as the faithful reader trusts them; a value it could
# not read for sure stays a picture of itself. The page is then drawn again
# with its lines, coloured boxes and logos, and read like a digital page, so
# its tables and paragraphs come out as Word tables and paragraphs.
#
# The rebuilt page is only read, never shown. Arabic is written in visual
# order, one glyph per letter, so its text reads back exactly; how it looks
# there does not matter.
# ---------------------------------------------------------------------------

_DIGITS = re.compile(r"[0-9\u0660-\u0669\u06F0-\u06F9]")
_LTR_RUN = re.compile(
    r"[0-9\u0660-\u0669\u06F0-\u06F9A-Za-z\u00C0-\u024F](?:[0-9\u0660-\u0669\u06F0-\u06F9A-Za-z\u00C0-\u024F/.,:@_\-]*[0-9\u0660-\u0669\u06F0-\u06F9A-Za-z\u00C0-\u024F])?"
)
_ARABIC_FACE: list = []


def _arabic_face():
    """
    MuPDF's own Noto Naskh Arabic: on every machine, Arabic letters and digits.

    Its presentation forms share glyphs with the letters, so a letter written
    with it would read back as its isolated form (ة as ﺓ). They are taken out
    of the font's map: each glyph then stands for one letter only.
    """
    if not _ARABIC_FACE:
        face = None
        try:
            import io

            from fontTools.ttLib import TTFont

            base = fitz.Font(script=6)
            if base.has_glyph(0x0628):
                font = TTFont(io.BytesIO(base.buffer))
                for table in font["cmap"].tables:
                    if table.isUnicode():
                        table.cmap = {
                            code: glyph for code, glyph in table.cmap.items()
                            if not (0xFB50 <= code <= 0xFDFF or 0xFE70 <= code <= 0xFEFF)
                        }
                # Its tall line (1.7 em, for stacked marks) would make two
                # close lines of small print overlap and read as one; the
                # page is only read, so the line is made as tall as Latin's.
                units = font["head"].unitsPerEm
                font["hhea"].ascent, font["hhea"].descent = int(0.9 * units), -int(0.3 * units)
                if "OS/2" in font:
                    table = font["OS/2"]
                    table.sTypoAscender, table.sTypoDescender = int(0.9 * units), -int(0.3 * units)
                    table.usWinAscent, table.usWinDescent = int(0.9 * units), int(0.3 * units)
                buffer = io.BytesIO()
                font.save(buffer)
                face = fitz.Font(fontbuffer=buffer.getvalue())
        except Exception:
            face = None
        _ARABIC_FACE.append(face)
    return _ARABIC_FACE[0]


def _visual(text: str) -> str:
    """Right-to-left text as it stands on the line, left to right; numbers and Latin keep their order."""
    pieces: list[str] = []
    at = 0
    for match in _LTR_RUN.finditer(text):
        if match.start() > at:
            pieces.append(text[at: match.start()][::-1])
        pieces.append(match.group(0))
        at = match.end()
    if at < len(text):
        pieces.append(text[at:][::-1])
    return "".join(reversed(pieces))


def _write_arabic(out: fitz.Page, word: _Word, placed: set[str]) -> None:
    """
    Right-to-left text in its box, word by word in visual order, with a
    clear gap between the words so they read back as words.
    """
    face = _arabic_face()
    if face is None:
        return
    latin = fitz.Font("helv")
    if "ar" not in placed:
        out.insert_font(fontname="ar", fontbuffer=face.buffer)
        placed.add("ar")
    size = word.size

    def segments(text: str) -> list[tuple[str, str]]:
        # Each stretch in the face that has its glyphs ("/" is not in the Arabic one).
        found: list[tuple[str, str]] = []
        for char in text:
            name = "ar" if face.has_glyph(ord(char)) else "helv"
            if found and found[-1][0] == name:
                found[-1] = (name, found[-1][1] + char)
            else:
                found.append((name, char))
        return found

    def length(parts: list[tuple[str, str]]) -> float:
        return sum((face if name == "ar" else latin).text_length(text, fontsize=size) for name, text in parts)

    tokens = [segments(token) for token in _visual(word.text).split()]
    widths = [length(parts) for parts in tokens]
    if not tokens or sum(widths) <= 0:
        return
    # Words read from a picture touch each other (their boxes meet): each
    # keeps a margin, so the gap between two words reads as a space.
    margin = min(max(1.2, 0.15 * size), (word.x1 - word.x0) * 0.15)
    room = (word.x1 - word.x0) - 2 * margin
    gap = 0.4 * size
    # Never wider than the face draws it: a stretched word reads back as
    # larger type. Only a word too long for its box is pressed together.
    stretch = max(0.4, min(1.0, (room - gap * (len(tokens) - 1)) / sum(widths)))
    used = sum(widths) * stretch + gap * (len(tokens) - 1)
    # Right-to-left text starts at the box's right edge.
    x = word.x1 - margin - used
    for parts, width in zip(tokens, widths):
        for name, text in parts:
            measure = face if name == "ar" else latin
            if stretch >= 0.999:
                try:
                    out.insert_text(fitz.Point(x, word.baseline), text, fontname=name, fontsize=size, color=word.color)
                except Exception:
                    pass
                x += measure.text_length(text, fontsize=size)
                continue
            # Pressed together letter by letter, each at its full size: a
            # squeezed word would read back as smaller type.
            for char in text:
                try:
                    out.insert_text(fitz.Point(x, word.baseline), char, fontname=name, fontsize=size, color=word.color)
                except Exception:
                    pass
                x += measure.text_length(char, fontsize=size) * stretch
        x += gap


def _arabic_length(text: str) -> float:
    """Width at 1 pt of text written by `_write_arabic`, without its margins."""
    face = _arabic_face()
    if face is None:
        return 0.0
    latin = fitz.Font("helv")
    tokens = _visual(text).split()
    total = sum(
        (face if face.has_glyph(ord(char)) else latin).text_length(char, fontsize=1.0)
        for token in tokens for char in token
    )
    return total + 0.4 * max(0, len(tokens) - 1)


def _hex_colour(value: str) -> tuple:
    value = (value or "").lstrip("#")
    if len(value) != 6:
        return (0.0, 0.0, 0.0)
    return tuple(int(value[i: i + 2], 16) / 255.0 for i in (0, 2, 4))


def _typed_words(payload) -> list[_Word]:
    """The values typed over the picture, as the faithful reader trusts them."""
    out: list[_Word] = []
    for line in payload.lines:
        text = (line.text or "").strip()
        if not text:
            continue
        chunks = [chunk for chunk in line.chunks if not chunk.space] or line.chunks
        word = _Word(text, float(line.x0), float(line.y0), float(line.x1), float(line.y1), 100.0)
        if chunks:
            word.color = _hex_colour(chunks[0].color)
            word.bold = sum(1 for chunk in chunks if chunk.bold) * 2 > len(chunks)
        word.size = float(line.size)
        word.baseline = float(line.baseline)
        out.append(word)
    return out


def _overlaps(word: _Word, box, margin: float = 0.5) -> bool:
    ix = min(word.x1, box[2] + margin) - max(word.x0, box[0] - margin)
    iy = min(word.y1, box[3] + margin) - max(word.y0, box[1] - margin)
    return ix > 0 and iy > 0 and ix * iy >= 0.3 * max(1e-6, (word.x1 - word.x0) * (word.y1 - word.y0))


def _grid_rules(rules: list[tuple], paper: tuple) -> list[tuple]:
    """
    The lines of a printed form's grid. A line the paper's colour all but
    hides is the blur beside a real line; a short line in another colour
    than the grid's is part of a logo, and stays in its picture.
    """
    def far(colour, other) -> float:
        return sum(abs(a - b) for a, b in zip(colour, other))

    paper_unit = tuple(v / 255.0 for v in paper)
    kept = [rule for rule in rules if far(rule[5], paper_unit) > 0.12]
    lengths: dict[tuple, float] = {}
    for rule in kept:
        key = tuple(round(v * 8) / 8 for v in rule[5])
        lengths[key] = lengths.get(key, 0.0) + abs(rule[2] - rule[0]) + abs(rule[3] - rule[1])
    if not lengths:
        return kept
    import colorsys

    main = max(lengths, key=lengths.get)
    main_hue, _l, main_sat = colorsys.rgb_to_hls(*main)

    def other_hue(colour) -> bool:
        # A lighter or darker stretch of the grid is the grid; a line in
        # another hue (a logo's red stroke on a teal grid) is not.
        hue, _light, sat = colorsys.rgb_to_hls(*colour)
        if main_sat < 0.15:
            return False
        if sat < 0.15:
            return True  # grey beside a coloured grid: a logo's stroke
        turn = abs(hue - main_hue)
        return min(turn, 1.0 - turn) > 0.11

    out = []
    for rule in kept:
        length = abs(rule[2] - rule[0]) + abs(rule[3] - rule[1])
        if length < 100 and other_hue(rule[5]):
            continue
        out.append(rule)
    return out


def _split_at_double_lines(rules: list[tuple], raw: list[tuple]) -> list[tuple]:
    """
    Two frames printed one under the other, a few points apart (a table and
    a box under it), are two grids: a column line does not run from one into
    the other unless the picture shows it there.
    """
    across = sorted((r for r in rules if abs(r[1] - r[3]) < 0.5), key=lambda r: r[1])
    down = [r for r in rules if abs(r[0] - r[2]) < 0.5 and abs(r[1] - r[3]) >= 0.5]
    gaps = []
    for upper, lower in zip(across, across[1:]):
        if 2.0 < lower[1] - upper[1] < 10.0:
            overlap = min(upper[2], lower[2]) - max(upper[0], lower[0])
            if overlap >= 0.8 * max(upper[2] - upper[0], lower[2] - lower[0]):
                gaps.append((upper[1], lower[1]))

    def seen(x: float, top: float, bottom: float) -> bool:
        ink = 0.0
        for r in raw:
            if abs(r[0] - r[2]) < 0.5 and abs(r[0] - x) <= 3.0:
                ink += max(0.0, min(bottom, max(r[1], r[3])) - max(top, min(r[1], r[3])))
        return ink >= 0.5 * (bottom - top)

    for top_line, bottom_line in gaps:
        cut: list[tuple] = []
        for rule in down:
            x, y0, _x, y1, thick, colour = rule
            if y0 < top_line - 1 and y1 > bottom_line + 1:
                cut.append((x, y0, x, top_line, thick, colour))
                if seen(x, bottom_line, y1):
                    cut.append((x, bottom_line, x, y1, thick, colour))
            else:
                cut.append(rule)
        down = cut
    return across + down


def _crop_mark(image, paper: tuple, box: tuple) -> tuple | None:
    """The ink inside a box, cut tight, on a clear background."""
    import numpy as np

    x0, y0, x1, y1 = (_px(v) for v in box)
    patch = image[max(0, y0): y1, max(0, x0): x1]
    if patch.size == 0:
        return None
    ink = _distance(patch, paper) > 80
    rows = np.where(ink.any(axis=1))[0]
    cols = np.where(ink.any(axis=0))[0]
    if len(rows) == 0 or len(cols) == 0 or int(ink.sum()) < _px(2) * _px(2) * 3:
        return None
    top, bottom, left, right = int(rows[0]), int(rows[-1]) + 1, int(cols[0]), int(cols[-1]) + 1
    patch = patch[top:bottom, left:right].copy()
    alpha = np.clip((_distance(patch, paper) - 40) * 3, 0, 255).astype(np.uint8)
    tight = ((max(0, x0) + left) / _ZOOM, (max(0, y0) + top) / _ZOOM, (max(0, x0) + right) / _ZOOM, (max(0, y0) + bottom) / _ZOOM)
    return tight, _png(patch, alpha)


def _marks_within_cells(image, paper: tuple, marks: list[tuple], rules: list[tuple]) -> list[tuple]:
    """
    A picture that a grid line runs through is pictures of two cells (logos
    in rows one under the other, joined by their captions): it is cut at the
    line, and each part keeps only its own ink.
    """
    out: list[tuple] = []
    for box, png in marks:
        wide = box[2] - box[0]
        tall = box[3] - box[1]
        cuts_y = sorted(
            r[1] for r in rules
            if abs(r[1] - r[3]) < 0.5 and box[1] + 2 < r[1] < box[3] - 2
            and min(r[2], box[2]) - max(r[0], box[0]) >= 0.8 * wide
        )
        cuts_x = sorted(
            r[0] for r in rules
            if abs(r[0] - r[2]) < 0.5 and box[0] + 2 < r[0] < box[2] - 2
            and min(r[3], box[3]) - max(r[1], box[1]) >= 0.8 * tall
        )
        if not cuts_y and not cuts_x:
            out.append((box, png))
            continue
        ys = [box[1]] + cuts_y + [box[3]]
        xs = [box[0]] + cuts_x + [box[2]]
        for top, bottom in zip(ys, ys[1:]):
            for left, right in zip(xs, xs[1:]):
                # Clear of the line itself.
                part = _crop_mark(image, paper, (left + (2 if left != box[0] else 0), top + (2 if top != box[1] else 0),
                                                right - (2 if right != box[2] else 0), bottom - (2 if bottom != box[3] else 0)))
                if part is not None:
                    out.append(part)
    return out


def _keep_apart(words: list[_Word]) -> None:
    """
    Words of one line read from a picture nearly touch. Written again each
    keeps clear of its neighbours by a space's width, so the text read back
    has its spaces: "abovetransaction" was two words.
    """
    for row in _lines_of(words):
        for left, right in zip(row, row[1:]):
            size = max(left.size, right.size)
            gap = right.x0 - left.x1
            want = 0.45 * size
            if gap >= want or right.x0 <= left.x0 or right.x1 <= left.x1:
                continue
            short = (want - gap) / 2.0
            # Never more than a fifth of either word.
            short = min(short, 0.2 * (left.x1 - left.x0), 0.2 * (right.x1 - right.x0))
            left.x1 -= short
            right.x0 += short


def _arabic_baselines(words: list[_Word]) -> None:
    """
    An Arabic word's box runs from its tallest letter to its lowest tail;
    the line sits about seven tenths of the way down. A line's words share
    the median of theirs; a word much taller than its line (a logo's name)
    keeps its own, and does not pull the line down onto the next one.
    """
    for row in _lines_of(words):
        arabic = [w for w in row if _ARABIC.search(w.text)]
        if not arabic:
            continue
        heights = sorted(w.y1 - w.y0 for w in arabic)
        usual = heights[len(heights) // 2]
        normal = [w for w in arabic if w.y1 - w.y0 <= usual * 1.4]
        spots = sorted(w.y0 + 0.72 * (w.y1 - w.y0) for w in normal)
        shared = spots[len(spots) // 2] if spots else None
        for word in arabic:
            if word in normal and shared is not None:
                word.baseline = shared
            else:
                word.baseline = word.y0 + 0.72 * (word.y1 - word.y0)


def rebuild_form_page(page: fitz.Page, scanned: bool = False) -> Rebuilt | None:
    """
    A page-sized printed picture with values typed over it, as a text page;
    None to keep it faithful. With `scanned`, a page that is only a picture
    (a scanned letter): every word is read from the picture.
    """
    from core import faithful

    if _arabic_face() is None:
        return None
    payload = faithful.read_page(page, "", background=True)
    if payload is None or not payload.background or not (payload.lines or scanned):
        return None
    width, height = float(page.rect.width), float(page.rect.height)
    # The page without its typed words: the printed form, and the values
    # that could not be read for sure.
    scratch = fitz.open()
    try:
        plain = scratch.new_page(width=width, height=height)
        plain.insert_image(plain.rect, stream=payload.background, keep_proportion=False)
        kept = [tuple(box) for box in (getattr(payload, "kept_boxes", None) or [])]
        typed = _typed_words(payload)
        printed = [
            word for word in _words(plain)
            # A value left in the picture stays a picture: its reading is not sure.
            if not any(_overlaps(word, box) for box in kept)
            # A typed value is already written once.
            and not any(_overlaps(word, (t.x0, t.y0, t.x1, t.y1)) for t in typed)
        ]
        if len(printed) < 10:
            return None
        image = _picture(plain)
    finally:
        scratch.close()
    paper = _paper(image)
    # Tiny print beside a logo is the logo's own caption: it stays in the
    # picture, as the logo shows it, not as loose words.
    heights = sorted(word.y1 - word.y0 for word in printed)
    usual = heights[len(heights) // 2]
    # Print much smaller than the page's text, or a reading that is no
    # word (a bracket, letters guessed in a drawing) is part of the logo it
    # stands by.
    tiny = [
        word for word in printed
        if word.y1 - word.y0 < max(6.5, 0.65 * usual)
        or word.conf < 70
        or not any(char.isalnum() for char in word.text)
    ]
    if tiny:
        # A list number ("١.") or a bracket in a line of ordinary words is
        # part of that line, not a scrap of a logo.
        small = set(map(id, tiny))
        for row in _lines_of(printed):
            plain = [w for w in row if id(w) not in small]
            if len(plain) < 2:
                continue
            for word in row:
                if id(word) in small and word.conf >= 40 and word.y1 - word.y0 >= 0.4 * usual:
                    small.discard(id(word))
        tiny = [word for word in tiny if id(word) in small]
    if tiny:
        rest = [word for word in printed if word not in tiny]
        # The logos as they are with every word taken out: a word beside
        # one is its caption.
        fills = _fills(image, printed, paper)
        rules = _rules(image, printed, fills, paper)
        first = _marks(image, printed, list(fills), rules, paper)
        def beside(word):
            return any(box[0] - 4 <= word.x1 and word.x0 <= box[2] + 4 and box[1] - 4 <= word.y1 and word.y0 <= box[3] + 4
                       for box, _png in first)
        def doubtful(word):
            # One letter in small print is a piece of a logo's caption.
            return word.conf < 70 or sum(1 for char in word.text if char.isalnum()) < 2

        printed = rest + [word for word in tiny if not doubtful(word) and not beside(word)]
    fills = _fills(image, printed, paper)
    _style_words(image, printed, fills, paper)
    _size_and_weight(image, printed, paper)
    _arabic_baselines(printed)
    rules = _grid_rules(_rules(image, printed, fills, paper), paper)
    # The grid keeps its lines even where a logo sits against them (the
    # pictures would take them as a signature's underline).
    marks = _marks(image, printed, fills, list(rules), paper)
    raw = list(rules)
    rules = _split_at_double_lines(_tidy_rules(rules, fills), raw)
    marks = _marks_within_cells(image, paper, marks, rules)
    # A value kept as a picture is one picture, its small marks (Arabic
    # zeros are dots) included, not the pieces the ink falls into.
    for box in kept:
        whole = _crop_mark(image, paper, (box[0] - 1.5, box[1] - 1.5, box[2] + 1.5, box[3] + 1.5))
        if whole is None:
            continue
        marks = [
            (mark, png) for mark, png in marks
            if not (mark[0] < box[2] + 1 and box[0] - 1 < mark[2] and mark[1] < box[3] + 1 and box[1] - 1 < mark[3])
        ] + [whole]
    # A word the picture of a logo already shows (its name under the
    # emblem) is not written a second time over it.
    def shown(word):
        area = max(1e-6, (word.x1 - word.x0) * (word.y1 - word.y0))
        for box, png in marks:
            if not png:
                continue
            across = min(word.x1, box[2]) - max(word.x0, box[0])
            down = min(word.y1, box[3]) - max(word.y0, box[1])
            if across > 0 and down > 0 and across * down >= 0.5 * area:
                return True
        return False

    printed = [word for word in printed if not shown(word)]
    # A picture that a written word reaches into loses that word: the word
    # is on the page once, as text.
    clean = None
    for index, (box, png) in enumerate(list(marks)):
        near = [
            word for word in printed
            if word.x0 < box[2] and box[0] < word.x1 and word.y0 < box[3] and box[1] < word.y1
        ]
        if not near or not png:
            continue
        if clean is None:
            clean = image.copy()
            for word in printed:
                clean[max(0, _px(word.y0 - 1)): _px(word.y1 + 1), max(0, _px(word.x0 - 1)): _px(word.x1 + 1)] = paper
        marks[index] = _crop_mark(clean, paper, box) or (box, b"")

    document = fitz.open()
    out = document.new_page(width=width, height=height)
    for x0, y0, x1, y1, colour in fills:
        out.draw_rect(fitz.Rect(x0, y0, x1, y1), color=None, fill=_snap_fill(colour), overlay=True)
    for x0, y0, x1, y1, thick, colour in rules:
        out.draw_line(fitz.Point(x0, y0), fitz.Point(x1, y1), color=colour, width=thick)
    for box, png in marks:
        if png:
            out.insert_image(fitz.Rect(box), stream=png, keep_proportion=False, overlay=True)
    placed: set[str] = set()
    _keep_apart(printed + typed)
    for word in printed + typed:
        if _ARABIC.search(word.text) or _DIGITS.search(word.text) and not re.search(r"[A-Za-z]", word.text):
            _write_arabic(out, word, placed)
            continue
        measure, font, fontfile = _face(word.bold)
        if fontfile and font not in placed:
            out.insert_font(fontname=font, fontfile=fontfile)
            placed.add(font)
        natural = measure.text_length(word.text, fontsize=word.size)
        if natural <= 0:
            continue
        # Never stretched: a stretched word reads back as another size of
        # type. A word too long for its box is set closer, letter by letter.
        stretch = max(0.6, min(1.0, (word.x1 - word.x0) / natural))
        baseline = word.baseline or word.y1 - (word.y1 - word.y0) * 0.22
        x = word.x0
        try:
            if stretch >= 0.999:
                out.insert_text(fitz.Point(x, baseline), word.text, fontname=font, fontsize=word.size, color=word.color)
                x += natural
            else:
                for char in word.text:
                    out.insert_text(fitz.Point(x, baseline), char, fontname=font, fontsize=word.size, color=word.color)
                    x += measure.text_length(char, fontsize=word.size) * stretch
            # A real space after the word: read back, words never run together.
            out.insert_text(fitz.Point(x, baseline), " ", fontname=font, fontsize=word.size, color=word.color)
        except Exception:
            continue
    return Rebuilt(document, out, len(printed) + len(typed), len(fills), len(rules), len(marks))


def _strip_tilt(ink) -> float:
    """The turn, in degrees, that makes the lines of print in a strip run level (projection profile)."""
    import cv2
    import numpy as np

    height, width = ink.shape
    best, angle = -1.0, 0.0
    # Coarse, then fine around the best.
    for step, span, around in ((0.25, 3.0, 0.0), (0.05, 0.25, None)):
        centre = angle if around is None else around
        for value in np.arange(centre - span, centre + span + 1e-9, step):
            turn = cv2.getRotationMatrix2D((width / 2, height / 2), float(value), 1.0)
            rotated = cv2.warpAffine(ink, turn, (width, height), flags=cv2.INTER_NEAREST)
            rows = rotated.sum(axis=1).astype(np.float64)
            score = float(((rows[1:] - rows[:-1]) ** 2).sum())
            if score > best:
                best, angle = score, float(value)
    return angle


def _layered(page: fitz.Page, infos=None) -> bool:
    """
    A scan stored in layers: a picture of the whole sheet with more pictures
    (masks of the print, in black and in colour) laid over it. Office
    scanners (Canon, Xerox, Ricoh) save pages so.
    """
    try:
        infos = infos if infos is not None else (page.get_image_info() or [])
    except Exception:
        return False
    area = float(page.rect.width * page.rect.height) or 1.0
    whole = [i for i in infos if fitz.Rect(i["bbox"]).get_area() >= 0.85 * area]
    return bool(whole) and len(infos) >= 2


def flattened(page: fitz.Page) -> tuple | None:
    """
    A layered scan drawn as one picture: (document, page), or None when the
    page is not one. Each layer would otherwise count as a picture of its
    own, and a page of print would look like a page of pictures.
    """
    import cv2
    import numpy as np

    try:
        if page.get_text("text").strip() or not _layered(page):
            return None
        pixmap = page.get_pixmap(matrix=fitz.Matrix(3.0, 3.0), alpha=False, colorspace=fitz.csRGB)
    except Exception:
        return None
    image = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(pixmap.height, pixmap.stride)[:, : pixmap.width * 3]
    image = image.reshape(pixmap.height, pixmap.width, 3)
    ok, encoded = cv2.imencode(".jpg", cv2.cvtColor(image, cv2.COLOR_RGB2BGR), [cv2.IMWRITE_JPEG_QUALITY, 92])
    if not ok:
        return None
    document = fitz.open()
    out = document.new_page(width=float(page.rect.width), height=float(page.rect.height))
    out.insert_image(out.rect, stream=encoded.tobytes(), keep_proportion=False)
    return document, out


def straightened(page: fitz.Page) -> tuple | None:
    """
    A scanned page photographed a little askew or bent, with its lines of
    print made level: (document, page), or None when it is level already
    or is not a plain scan.

    A phone scan is often turned by a different amount at the top and at
    the bottom of the sheet. Across the page a line then drifts by more
    than the gap between lines, and the reader joins words of two lines.
    The tilt is measured in bands down the page and each band is levelled
    by its own amount.
    """
    import cv2
    import numpy as np

    try:
        if page.get_text("text").strip():
            return None
        infos = page.get_image_info() or []
    except Exception:
        return None
    area = float(page.rect.width * page.rect.height) or 1.0
    if not infos or max(fitz.Rect(i["bbox"]).get_area() for i in infos) < 0.85 * area:
        return None
    # An office scanner's layered page (a colour picture under sharp masks
    # of its print) is drawn finer, at about the masks' own resolution.
    zoom = 3.0 if _layered(page, infos) else 2.0
    pixmap = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False, colorspace=fitz.csRGB)
    image = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(pixmap.height, pixmap.stride)[:, : pixmap.width * 3]
    image = image.reshape(pixmap.height, pixmap.width, 3).copy()
    grey = cv2.cvtColor(image, cv2.COLOR_RGB2GRAY)
    ink = (grey < 140).astype(np.uint8)
    height, width = grey.shape
    bands = 8
    middles: list[float] = []
    tilts: list[float] = []
    for index in range(bands):
        top, bottom = height * index // bands, height * (index + 1) // bands
        part = ink[top:bottom]
        if part.mean() < 0.01:
            continue  # blank: nothing to measure
        middles.append((top + bottom) / 2.0)
        tilts.append(_strip_tilt(part))
    if len(middles) < 2 or max(abs(t) for t in tilts) < 0.2:
        return None
    if max(abs(t) for t in tilts) > 4.0:
        return None  # a picture turned on purpose, or no lines of print
    fit = np.polyfit(middles, tilts, min(2, len(middles) - 1))
    rows, columns = np.mgrid[0:height, 0:width].astype(np.float32)
    turn = np.deg2rad(np.clip(np.polyval(fit, rows[:, 0]), -4.0, 4.0))[:, None].astype(np.float32)
    source_rows = (rows + (columns - width / 2.0) * np.tan(turn)).astype(np.float32)
    level = cv2.remap(image, columns, source_rows, cv2.INTER_LINEAR, borderMode=cv2.BORDER_REPLICATE)
    ok, encoded = cv2.imencode(".jpg", cv2.cvtColor(level, cv2.COLOR_RGB2BGR), [cv2.IMWRITE_JPEG_QUALITY, 92])
    if not ok:
        return None
    document = fitz.open()
    out = document.new_page(width=float(page.rect.width), height=float(page.rect.height))
    out.insert_image(out.rect, stream=encoded.tobytes(), keep_proportion=False)
    return document, out
