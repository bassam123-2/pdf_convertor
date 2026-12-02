# -*- coding: utf-8 -*-
"""
A scanned form as Word objects, each of which can be typed in, moved or deleted.

The scan is read once more, after its printed words were taken out:

* a field line (the line after "User Name:") becomes a field: a text box
  standing on the line, its bottom border the line itself. Typing there
  writes on the line. Handwriting the form carried on that line is read and
  put in the field as text;
* a small square becomes a Word check box (click: ☐ ↔ ☒), ticked when the
  scan had a tick in it;
* a closed box (an "SD#" or "Date" box) becomes a bordered text box one can
  type in; a large frame round a section becomes a rectangle behind the text;
* an upright line becomes a line shape;
* the ink left after all that (a logo, a signature, a stamp) becomes one
  small picture per mark, with a see-through background.

Nothing is drawn behind the page: deleting every object leaves a white page.
Positions are in PDF points.
"""

from __future__ import annotations

from dataclasses import dataclass, field

import fitz

# The scan is read at this many pixels per point.
_ZOOM = 3.0


@dataclass
class FormField:
    bbox: tuple[float, float, float, float]  # the box above the line; bottom = the line
    text: str = ""


@dataclass
class FormBox:
    bbox: tuple[float, float, float, float]
    frame: bool = False  # a large frame round a section: drawn behind, no text


@dataclass
class FormCheck:
    bbox: tuple[float, float, float, float]
    checked: bool = False


@dataclass
class FormRule:
    bbox: tuple[float, float, float, float]  # a thin upright line


@dataclass
class FormPicture:
    bbox: tuple[float, float, float, float]
    png: bytes = b""


@dataclass
class FormObjects:
    # Printed words that are not text after all: a check box read as
    # letters ("LJ"), or handwriting in coloured ink.
    absorbed: set = field(default_factory=set)
    handwritten: set = field(default_factory=set)
    fields: list[FormField] = field(default_factory=list)
    boxes: list[FormBox] = field(default_factory=list)
    checks: list[FormCheck] = field(default_factory=list)
    rules: list[FormRule] = field(default_factory=list)
    pictures: list[FormPicture] = field(default_factory=list)


def read_form(page: fitz.Page, printed: list, unsure: list) -> FormObjects:
    """
    The form's objects. `printed` are the words written as text boxes (they
    are taken out of the scan first); `unsure` are the other words the
    reader found (handwriting, mostly), used as the text of the fields.
    """
    import cv2
    import numpy as np

    z = _ZOOM
    pix = page.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
    colour = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.stride)[:, : pix.width * 3]
    colour = colour.reshape(pix.height, pix.width, 3).copy()
    gray = cv2.cvtColor(colour, cv2.COLOR_RGB2GRAY)
    ink = 255 - cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY, 31, 15)
    height, width = ink.shape

    def px(box) -> tuple[int, int, int, int]:
        x0, y0, x1, y1 = box
        return (max(0, int(x0 * z)), max(0, int(y0 * z)), min(width, int(x1 * z) + 1), min(height, int(y1 * z) + 1))

    objects = FormObjects()
    taken = np.zeros_like(ink)
    # Check boxes first, before anything is taken out: a reader may have
    # read a box as a word ("LJ", "[]"), and those words are the box.
    for x, y, w, h in _squares(ink, z):
        inner = ink[y + int(2.2 * z): y + h - int(2.2 * z), x + int(2.2 * z): x + w - int(2.2 * z)]
        ticked = inner.size > 0 and float(inner.mean()) > 255 * 0.07
        objects.checks.append(FormCheck((x / z, y / z, (x + w) / z, (y + h) / z), ticked))
        taken[max(0, y - 2): y + h + 2, max(0, x - 2): x + w + 2] = 255
    objects.absorbed = {
        id(atom) for atom in printed
        if any(c.bbox[0] - 2 <= (atom.x0 + atom.x1) / 2 <= c.bbox[2] + 2 and c.bbox[1] - 2 <= (atom.y0 + atom.y1) / 2 <= c.bbox[3] + 2 for c in objects.checks)
    }
    ink[taken > 0] = 0

    # A word written in coloured ink (a blue or red pen) is handwriting, how
    # ever sure the reader was: it stays the hand's own mark.
    for atom in printed:
        if id(atom) in objects.absorbed:
            continue
        x0, y0, x1, y1 = px((atom.x0, atom.y0, atom.x1, atom.y1))
        patch = colour[y0:y1, x0:x1].reshape(-1, 3).astype(int)
        if patch.size == 0:
            continue
        dark = patch[patch.sum(axis=1) < 3 * 150]
        coloured = (dark.max(axis=1) - dark.min(axis=1)) > 45 if len(dark) else dark
        # The darkest quarter of the box is the stroke itself, whatever the
        # box's margin holds (paper, a dotted line). Black type there spreads
        # its red, green and blue by about 5-21; a blue or red pen by 28 and
        # more. A reader sure of the word (Paddle reads a neat hand at 100)
        # does not make it print.
        sums = patch.sum(axis=1)
        core_ink = patch[sums <= np.percentile(sums, 25)]
        spread = float(np.median(core_ink.max(axis=1) - core_ink.min(axis=1))) if len(core_ink) >= 12 else 0.0
        if (len(dark) >= 12 and float(coloured.mean()) > 0.5) or spread >= 26:
            objects.absorbed.add(id(atom))
            objects.handwritten.add(id(atom))

    # The printed words are text boxes already.
    for atom in printed:
        if id(atom) in objects.handwritten:
            continue
        x0, y0, x1, y1 = px((atom.x0 - 0.6, atom.y0 - 0.6, atom.x1 + 0.6, atom.y1 + 0.6))
        ink[y0:y1, x0:x1] = 0

    # Straight lines: long runs of ink across, and down.
    across = cv2.morphologyEx(ink, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (int(24 * z), 1)))
    down = cv2.morphologyEx(ink, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, int(7 * z))))
    lines = cv2.dilate(cv2.bitwise_or(across, down), np.ones((3, 3), np.uint8))

    count, labels, stats, _centres = cv2.connectedComponentsWithStats(lines)
    for k in range(1, count):
        x, y, w, h, area = (int(v) for v in stats[k])
        if w < 6 * z and h < 6 * z:
            continue
        box = (x / z, y / z, (x + w) / z, (y + h) / z)
        region = labels[y:y + h, x:x + w] == k
        perimeter = _perimeter_share(region)
        if w >= 20 * z and h >= 10 * z and perimeter > 0.7:
            frame = h > 40 * z
            objects.boxes.append(FormBox(box, frame))
            # A frame's own edges are drawn by the box; lines inside it are
            # fields or rules of their own.
            edge = np.zeros_like(region, dtype=np.uint8)
            t = int(3 * z)
            edge[:t, :] = 1
            edge[-t:, :] = 1
            edge[:, :t] = 1
            edge[:, -t:] = 1
            taken[y:y + h, x:x + w][(edge > 0) & region] = 255
            continue
    # Lines not part of a box: field lines across, rules down.
    loose_across = cv2.bitwise_and(across, cv2.bitwise_not(cv2.dilate(taken, np.ones((5, 5), np.uint8))))
    count, _labels, stats, _c = cv2.connectedComponentsWithStats(loose_across)
    for k in range(1, count):
        x, y, w, h, _area = (int(v) for v in stats[k])
        if w < 24 * z or h > 4 * z:
            continue
        line_y = (y + h / 2) / z
        x0, x1 = x / z, (x + w) / z
        if y < height * 0.025 or y > height * 0.975 or x + w > width * 0.985 or x < width * 0.015:
            continue  # the sheet's own edge in the photo, not a field
        objects.fields.append(FormField((x0, line_y - 13.0, x1, line_y)))
        taken[y:y + h, x:x + w][loose_across[y:y + h, x:x + w] > 0] = 255
    loose_down = cv2.bitwise_and(down, cv2.bitwise_not(cv2.dilate(taken, np.ones((5, 5), np.uint8))))
    count, _labels, stats, _c = cv2.connectedComponentsWithStats(loose_down)
    for k in range(1, count):
        x, y, w, h, _area = (int(v) for v in stats[k])
        if h < 18 * z or w > 4 * z:
            continue  # a short upright stroke is a letter or a tick, not a rule
        objects.rules.append(FormRule((x / z, y / z, (x + w) / z, (y + h) / z)))
        taken[y:y + h, x:x + w][loose_down[y:y + h, x:x + w] > 0] = 255

    # Handwriting on a field stays the hand's own mark (one picture over the
    # field, below): no reader on this computer reads handwriting well
    # enough to type it, and a wrong reading is worse than the mark. A word
    # the reader is fairly sure of (a typed entry) is the field's text.
    for form_field in objects.fields:
        x0, y0, x1, y1 = form_field.bbox
        words = [
            atom for atom in unsure
            if x0 - 2 <= (atom.x0 + atom.x1) / 2 <= x1 + 2 and y0 - 6 <= (atom.y0 + atom.y1) / 2 <= y1 + 2
        ]
        if words and min(float(getattr(a, "conf", 0)) for a in words) >= 72:
            words.sort(key=lambda atom: atom.x0)
            form_field.text = " ".join(atom.text.strip() for atom in words if atom.text.strip())
            fx0, fy0, fx1, fy1 = px((x0, min(y0, min(a.y0 for a in words) - 1), x1, y1 - 1.2))
            ink[fy0:fy1, fx0:fx1] = 0  # the text replaces the mark

    # What is left is marks: a logo, a signature, a stamp. One picture each.
    # Only the lines that became objects leave the ink: the upright strokes
    # of handwriting and of a logo stay with their mark.
    rest = cv2.bitwise_and(ink, cv2.bitwise_not(cv2.dilate(taken, np.ones((5, 5), np.uint8))))
    for check in objects.checks:
        cx0, cy0, cx1, cy1 = px(check.bbox)
        rest[cy0:cy1, cx0:cx1] = 0  # the tick is the check box's state
    rest = cv2.morphologyEx(rest, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))
    groups = cv2.dilate(rest, cv2.getStructuringElement(cv2.MORPH_RECT, (int(12 * z), int(8 * z))))
    count, _labels, stats, _c = cv2.connectedComponentsWithStats(groups)
    for k in range(1, count):
        x, y, w, h, _area = (int(v) for v in stats[k])
        piece = rest[y:y + h, x:x + w]
        if piece.size == 0 or int((piece > 0).sum()) < 40 * z * z or (w < 8 * z and h < 8 * z):
            continue
        edge = 0.03
        if y < height * edge or y + h > height * (1 - edge) or x < width * edge or x + w > width * (1 - edge):
            if float((piece > 0).mean()) < 0.05:
                continue  # the scan's shadow at the sheet's edge, not a mark
        objects.pictures.append(FormPicture((x / z, y / z, (x + w) / z, (y + h) / z), _cut_out(colour, piece, x, y)))
    return objects


def _squares(ink, z: float) -> list[tuple[int, int, int, int]]:
    """Small squares drawn in ink: check boxes, as (x, y, w, h) in pixels."""
    import cv2

    contours, _hierarchy = cv2.findContours(ink, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
    found: list[tuple[int, int, int, int]] = []
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        if not (7 * z <= w <= 26 * z and 7 * z <= h <= 26 * z and 0.7 <= w / max(h, 1) <= 1.45):
            continue
        perimeter = cv2.arcLength(contour, True)
        corners = cv2.approxPolyDP(contour, 0.06 * perimeter, True)
        if len(corners) != 4 or not cv2.isContourConvex(corners):
            continue
        # A box has square corners; a round letter ("O") approximated by four
        # points has them at the middle of its sides.
        reach = 0.28 * min(w, h)
        if not all(
            min(abs(px - cx) + abs(py - cy) for cx, cy in ((x, y), (x + w, y), (x, y + h), (x + w, y + h))) <= reach
            for px, py in corners.reshape(-1, 2)
        ):
            continue
        if cv2.contourArea(contour) < w * h * 0.7:
            continue
        # The stroke's outer and inner edges are two contours of one box.
        if any(abs(x - a) <= 4 * z and abs(y - b) <= 4 * z and abs(w - c) <= 8 * z for a, b, c, _d in found):
            continue
        found.append((x, y, w, h))
    return found


def _perimeter_share(region) -> float:
    """How much of a component's bounding box edge is ink: near 1 for a box."""
    import numpy as np

    h, w = region.shape
    if h < 3 or w < 3:
        return 0.0
    t = max(1, min(h, w) // 8, 3)
    top = region[:t, :].any(axis=0).mean()
    bottom = region[-t:, :].any(axis=0).mean()
    left = region[:, :t].any(axis=1).mean()
    right = region[:, -t:].any(axis=1).mean()
    return float(np.mean([top, bottom, left, right]))


def _cut_out(colour, mask, x: int, y: int) -> bytes:
    """The mark's own pixels on a see-through ground, as PNG."""
    import cv2
    import numpy as np

    h, w = mask.shape
    patch = colour[y:y + h, x:x + w]
    alpha = cv2.dilate(mask, np.ones((3, 3), np.uint8))
    rgba = np.dstack([patch, alpha]).astype(np.uint8)
    ok, data = cv2.imencode(".png", cv2.cvtColor(rgba, cv2.COLOR_RGBA2BGRA))
    return data.tobytes() if ok else b""
