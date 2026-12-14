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
    return out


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
        for word in row:
            unit = _face(word.bold)[0].text_length(word.text, fontsize=1.0)
            if unit > 0 and len(word.text) >= 3:
                sizes.append((word.x1 - word.x0) / unit)
        heights = sorted(w.y1 - w.y0 for w in row)
        tall = heights[len(heights) // 2]
        size = float(np.median(sizes)) if sizes else tall * 0.78
        size = max(tall * 0.55, min(size, tall * 1.05))
        baseline = _baseline(image, row, paper)
        for word in row:
            word.size = size
            word.baseline = baseline
    # A numbered list sets every item's lead-in the same way: when most of
    # them read bold, the few that read thin are bold too.
    numbered = [item for item in leads if re.fullmatch(r"[(\[]?\d{1,3}[.)]", item[0][0].text)]
    if len(numbered) >= 3 and sum(1 for item in numbered if item[2]) * 2 > len(numbered):
        for row, span, lead in numbered:
            if not lead and row[span[0]].text[:1].isupper():
                _set_lead(row, span, True)
    _snap_sizes(words)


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
        near = [size for size in common if abs(size - word.size) <= word.size * 0.12]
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
    behind = paper
    corners = np.concatenate([band[:2].reshape(-1, 3), band[-2:].reshape(-1, 3)])
    if len(corners):
        behind = tuple(int(v) for v in np.median(corners, axis=0))
    ink = (_distance(band, behind) > 90).sum(axis=1)
    if ink.max() <= 0:
        return bottom - (bottom - top) * 0.22
    rows = np.where(ink >= ink.max() * 0.3)[0]
    return top + (int(rows[-1]) + 1) / _ZOOM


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
                continue  # a bar, not a line: the fills take bars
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


def _gathered(boxes: list[tuple], rules: list[tuple], fills: list[tuple]) -> list[tuple]:
    """
    Pieces of one mark on the paper join: a signature's strokes, broken where
    a word or a stroke was taken out, are one picture again. A straight
    stroke inside it (a signature's underline, read as a rule) joins it too,
    and is no longer drawn as a line.
    """
    def on_fill(box):
        x, y, w, h = box
        return any(_px(f[0]) - 3 <= x and _px(f[1]) - 3 <= y and x + w <= _px(f[2]) + 3 and y + h <= _px(f[3]) + 3 for f in fills)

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


def _fill_shading(box: tuple, fills: list[tuple]) -> bool:
    """A piece that is most of a fill, and within it: the fill's own shading."""
    x, y, w, h = box
    pad = _px(3)
    for fill in fills:
        fx0, fy0, fx1, fy1 = (_px(v) for v in fill[:4])
        if fx0 - pad <= x and fy0 - pad <= y and x + w <= fx1 + pad and y + h <= fy1 + pad:
            if w * h > 0.4 * (fx1 - fx0) * (fy1 - fy0):
                return True
    return False


def _span(boxes: list[tuple]) -> tuple:
    x0 = min(b[0] for b in boxes)
    y0 = min(b[1] for b in boxes)
    x1 = max(b[0] + b[2] for b in boxes)
    y1 = max(b[1] + b[3] for b in boxes)
    return (x0, y0, x1 - x0, y1 - y0)


def _tidy_rules(rules: list[tuple], fills: list[tuple] = ()) -> list[tuple]:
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
            if bottom < y - 0.5 and y - bottom <= 60.0 and y <= lowest + 0.5:
                bottom = y
        for y in reversed(crossing):
            if y < top - 0.5 and top - y <= 60.0 and y >= highest - 0.5:
                top = y
        return (x, top, x, bottom, thick, colour)

    down = [extend_down(r) for r in down]

    # A column line that stops at a coloured header bar runs on through it:
    # the bar's own white gaps were the column lines there.
    def through_bar(rule):
        x, top, _x, bottom, thick, colour = rule
        for fill in fills:
            if fill[0] + 2 < x < fill[2] - 2 and abs(top - fill[3]) <= 4.0:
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
    boxes = [box for box in boxes if not _fill_shading(box, fills)]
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
        host = next((fill for fill in fills if fill[0] - 1 <= box[0] and fill[1] - 1 <= box[1] and box[2] <= fill[2] + 1 and box[3] <= fill[3] + 1), None)
        if host is not None and (box[2] - box[0]) * (box[3] - box[1]) > 0.4 * (host[2] - host[0]) * (host[3] - host[1]):
            continue  # the fill's own shading (a printed gradient, scan noise), not a mark on it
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
    rules = _tidy_rules(rules, fills)

    document = fitz.open()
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
