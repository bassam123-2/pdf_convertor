# -*- coding: utf-8 -*-
"""
PDF to PowerPoint: one slide for each page, Arabic and English alike.

Each slide is built in layers, the way the page was printed:

* the page's graphics with its text taken out (shapes, fills, rules,
  logos) as one picture at the back;
* the photos and pictures of the page as their own picture objects, so
  they can be moved and resized, whenever nothing is drawn over them;
* the text as editable text boxes in the PDF's fonts, sizes, colours and
  weight. Lines that belong together (a paragraph, a list) share one box,
  one paragraph per printed line, so the slide keeps the PDF's line breaks
  and still edits as a paragraph. Arabic boxes read right to left.

Pages without a text layer are read from their picture: a neat printed
English page is rebuilt with its layout first (as in the Word tab); other
scans keep their picture with the words painted out and written over it as
text. The "picture" mode puts each page on its slide as an exact picture.
"""

from __future__ import annotations

import io
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable
from xml.sax.saxutils import escape

import fitz

from core import faithful
from core.faithful import FaithfulPage, Line

# Text read as a dict without decoding every picture on the page: the
# pictures made each read about thirty times slower and were never used.
TEXT_ONLY_DICT = fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES

_EMU = 12700
_ARABIC = re.compile("[؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿]")
_XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
# Where the first baseline sits in a PowerPoint line set to an exact
# spacing, as a share of that spacing. Measured on PowerPoint and LibreOffice.
_BASELINE_SHARE = 0.8


class PptxError(Exception):
    """A PDF that cannot be turned into slides, with a reason a person can read."""


@dataclass
class PptxResult:
    slides: int = 0
    text_boxes: int = 0
    tables: int = 0
    pictures: int = 0
    scanned: int = 0
    rebuilt: int = 0
    picture_slides: int = 0
    notes: list[str] = field(default_factory=list)


@dataclass
class _Group:
    """Lines printed as one block: one text box, one paragraph per line."""

    lines: list[Line]
    align: str  # "l", "r" or "ctr"
    rtl: bool


# --------------------------------------------------------------------------
# Reading a page


def _scan_page(page: fitz.Page) -> bool:
    """No usable text layer: the words have to be read from the picture."""
    text = page.get_text("text").strip()
    if len(text) >= 20:
        return False
    return bool(page.get_images()) or bool(page.get_drawings())


def _liftable(page: fitz.Page) -> list[tuple[fitz.Rect, float]]:
    """
    Where the page's pictures can stand as their own objects, with the zoom
    that keeps their own resolution.

    A picture is lifted only when it is upright, smaller than the page, no
    other picture touches it, and nothing other than text is painted over it
    afterwards: what is drawn on top of it stays with it in the background.
    """
    try:
        log = page.get_bboxlog()
        infos = page.get_image_info(xrefs=True)
    except Exception:
        return []
    area = float(page.rect.width * page.rect.height) or 1.0
    images = [(index, fitz.Rect(box)) for index, (kind, box) in enumerate(log) if kind == "fill-image"]
    picked: list[tuple[fitz.Rect, float]] = []
    for info in infos:
        rect = fitz.Rect(info.get("bbox")) & page.rect
        if rect.is_empty or rect.width < 12 or rect.height < 12:
            continue
        if rect.width * rect.height > area * 0.85:
            continue
        a, b, c, d = (info.get("transform") or (1, 0, 0, 1, 0, 0))[:4]
        if abs(b) > 1e-3 or abs(c) > 1e-3 or a <= 0 or d <= 0:
            continue
        place = next((index for index, box in images if abs(box.x0 - rect.x0) < 1 and abs(box.y0 - rect.y0) < 1), None)
        if place is None:
            continue
        if any(index != place and not (box & rect).is_empty and (box & rect).get_area() > 4 for index, box in images):
            continue
        covered = False
        for kind, box in log[place + 1:]:
            if "text" in kind or kind.startswith("ignore") or "clip" in kind:
                continue
            overlap = fitz.Rect(box) & rect
            if not overlap.is_empty and overlap.width * overlap.height > 4:
                covered = True
                break
        if covered or any(abs(rect.x0 - other.x0) < 1 and abs(rect.y0 - other.y0) < 1 for other, _ in picked):
            continue
        native = max(int(info.get("width") or 0) / max(rect.width, 1.0), int(info.get("height") or 0) / max(rect.height, 1.0))
        picked.append((rect, max(2.0, min(4.0, native))))
    return picked


def _text_free_copy(page: fitz.Page) -> fitz.Document:
    scratch = fitz.open()
    scratch.insert_pdf(page.parent, from_page=page.number, to_page=page.number)
    copy = scratch[0]
    if copy.rotation:
        copy.remove_rotation()
    copy.add_redact_annot(copy.rect, fill=False, cross_out=False)
    copy.apply_redactions(
        images=fitz.PDF_REDACT_IMAGE_NONE,
        graphics=fitz.PDF_REDACT_LINE_ART_NONE,
        text=fitz.PDF_REDACT_TEXT_REMOVE,
    )
    return scratch


def _split_pictures(page: fitz.Page, places: list[tuple[fitz.Rect, float]]) -> tuple[bytes, list[tuple[fitz.Rect, bytes]]]:
    """
    The pictures as they show on the page (clip and mask included), and the
    page without its text and without those pictures.
    """
    scratch = _text_free_copy(page)
    try:
        copy = scratch[0]
        pictures = []
        for rect, zoom in places:
            pixmap = copy.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=rect, alpha=False)
            pictures.append((rect, pixmap.tobytes("png")))
        for rect, _zoom in places:
            copy.add_redact_annot(rect, fill=False, cross_out=False)
        copy.apply_redactions(
            images=fitz.PDF_REDACT_IMAGE_REMOVE,
            graphics=fitz.PDF_REDACT_LINE_ART_NONE,
            text=fitz.PDF_REDACT_TEXT_NONE,
        )
        zoom = faithful._zoom(copy)
        background = faithful._encode(copy.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False))
        return background, pictures
    finally:
        scratch.close()


@dataclass
class _Slide:
    width: float
    height: float
    background: bytes = b""
    lines: list[Line] = field(default_factory=list)
    pictures: list[tuple[fitz.Rect, bytes]] = field(default_factory=list)
    links: list = field(default_factory=list)
    tables: list = field(default_factory=list)
    # Border colour and weight per table, sampled from the page's own rules.
    borders: list = field(default_factory=list)
    kind: str = "text"  # "text", "scan", "rebuilt", "picture"
    notes: list[str] = field(default_factory=list)


def _picture_slide(page: fitz.Page, note: str = "") -> _Slide:
    zoom = faithful._zoom(page)
    pixmap = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    slide = _Slide(float(page.rect.width), float(page.rect.height), faithful._encode(pixmap), kind="picture")
    if note:
        slide.notes.append(note)
    return slide


def _digital_slide(page: fitz.Page, repair: str = "") -> _Slide:
    payload = faithful.read_page(page, repair, background=True)
    width, height = float(page.rect.width), float(page.rect.height)
    if not payload.lines and not payload.tables:
        return _Slide(width, height, payload.background, kind="picture", notes=list(payload.notes))
    slide = _Slide(width, height, payload.background, list(payload.lines), links=list(payload.links), notes=list(payload.notes))
    slide.tables = list(payload.tables or [])
    slide.borders = [_border_of(page, table.bbox) for table in slide.tables]
    for table in slide.tables:
        try:
            _cells_from_page(page, table)
        except Exception:
            pass
    if payload.kept_in_picture:
        # Some text stays in the picture; the background read_page drew is right.
        return slide
    places = _liftable(page)
    if places:
        try:
            background, pictures = _split_pictures(page, places)
            # Native tables cover their own region, as in read_page's picture.
            covered = [t.bbox for t in payload.tables if t.rows and (getattr(t, "usable", True) or getattr(t, "fallback_png", b""))]
            if covered:
                from core import table_rebuild

                background = table_rebuild.paint_out_regions(background, width, height, covered, faithful._zoom(page))
            slide.background, slide.pictures = background, pictures
        except Exception:
            slide.pictures = []
    return slide


def _scanned_slide(page: fitz.Page, number: int, repair: str = "") -> _Slide:
    width, height = float(page.rect.width), float(page.rect.height)
    try:
        form = faithful.looks_like_form(page)
    except Exception:
        form = False
    # A form (boxes, handwriting) keeps its own picture: rebuilding it would
    # type the handwriting and redraw the boxes.
    if not form and os.environ.get("PDF_TOOL_SCAN_REBUILD", "1") != "0":
        try:
            from core import scan_rebuild

            rebuilt = scan_rebuild.rebuild_page(page)
        except Exception:
            rebuilt = None
        if rebuilt is not None:
            try:
                slide = _digital_slide(rebuilt.page, repair)
                if slide.lines:
                    slide.width, slide.height = width, height
                    slide.kind = "rebuilt"
                    slide.notes.append(f"Page {number}: no text layer; the page was rebuilt from its picture with its layout.")
                    return slide
            except Exception:
                pass
            finally:
                try:
                    rebuilt.document.close()
                except Exception:
                    pass
    try:
        reading = faithful.page_reading(page, keep_unread=True, from_picture=True)
        payload = faithful.read_page(page, repair, background=False, from_picture=True)
    except Exception as exc:
        return _picture_slide(page, f"Page {number}: the words could not be read ({exc}); the page is a picture.")
    if payload is None or len(payload.lines) < 1:
        return _picture_slide(page, f"Page {number}: no words were found; the page is a picture.")
    words = [atom for atom in reading.atoms if atom.text.strip()]
    try:
        background = faithful._scan_without_words(page, words)
    except Exception:
        return _picture_slide(page, f"Page {number}: the page picture could not be cleaned; the page is a picture.")
    try:
        _ink_colours(page, payload.lines)
    except Exception:
        pass
    slide = _Slide(width, height, background, list(payload.lines), kind="scan")
    # The scan keeps its own grid; the table's words sit on it in cells
    # without borders or fills.
    slide.tables = [table for table in payload.tables or [] if table.rows and getattr(table, "usable", True)]
    slide.borders = [None] * len(slide.tables)
    slide.notes.append(f"Page {number}: no text layer; its words were read from the page picture.")
    return slide


def _ink_colours(page: fitz.Page, lines: list[Line]) -> None:
    """
    Each line read from a picture takes the colour of its own ink.

    The ink is the darkest third of the pixels in the line's box; a colour
    close to grey or black is written as black, so a dark print stays one
    clean colour and only a coloured title or link keeps its hue.
    """
    import numpy as np

    zoom = 2.0
    pixmap = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False, colorspace=fitz.csRGB)
    image = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(pixmap.height, pixmap.width, pixmap.n)[:, :, :3]
    for line in lines:
        x0, x1 = int(max(0, line.x0 * zoom)), int(min(pixmap.width, line.x1 * zoom))
        y0, y1 = int(max(0, line.y0 * zoom)), int(min(pixmap.height, line.y1 * zoom))
        if x1 - x0 < 3 or y1 - y0 < 3:
            continue
        box = image[y0:y1, x0:x1].reshape(-1, 3).astype(np.int32)
        light = box.sum(axis=1)
        paper = np.percentile(light, 90)
        ink = box[light < paper - 150]
        if len(ink) < 12:
            continue
        ink = ink[ink.sum(axis=1) <= np.percentile(ink.sum(axis=1), 40)]
        r, g, b = (int(v) for v in np.median(ink, axis=0))
        spread = max(r, g, b) - min(r, g, b)
        colour = "000000" if spread < 40 or max(r, g, b) < 70 else f"{r:02X}{g:02X}{b:02X}"
        for chunk in line.chunks:
            chunk.color = colour


def read_slide(page: fitz.Page, number: int, mode: str = "editable", repair: str = "") -> _Slide:
    if mode == "picture":
        return _picture_slide(page)
    try:
        if _scan_page(page):
            return _scanned_slide(page, number, repair)
        return _digital_slide(page, repair)
    except Exception as exc:
        return _picture_slide(page, f"Page {number}: the page could not be read ({exc}); it is a picture.")


def _border_of(page: fitz.Page, bbox) -> tuple[str, float] | None:
    """The colour and weight of the rules drawn inside a table, or None when it has none."""
    from collections import Counter

    box = fitz.Rect(bbox) + (-2, -2, 2, 2)
    votes: Counter = Counter()
    weights: list[float] = []
    try:
        drawings = page.get_drawings()
    except Exception:
        return None
    for drawing in drawings:
        rect = fitz.Rect(drawing.get("rect"))
        # A ruled line has no height (or no width): give it some to compare.
        grown = rect + (-0.5, -0.5, 0.5, 0.5)
        if not grown.intersects(box) or not box.contains(rect.tl) and not box.contains(rect.br):
            continue
        if (drawing.get("fill_opacity") or 1.0) < 0.5 and not drawing.get("color"):
            continue
        thin = min(rect.width, rect.height)
        longest = max(rect.width, rect.height)
        colour = None
        weight = 0.0
        if drawing.get("color") and drawing.get("type") in ("s", "fs"):
            colour = drawing["color"]
            weight = float(drawing.get("width") or 0.5)
        elif drawing.get("fill") and thin <= 1.6 and longest >= 6:
            colour = drawing["fill"]
            weight = thin
        if colour is None or len(colour) < 3:
            continue
        hexed = "".join(f"{int(round(max(0.0, min(1.0, v)) * 255)):02X}" for v in colour[:3])
        votes[hexed] += longest
        weights.append(weight)
    if not votes:
        return None
    weights.sort()
    colour = votes.most_common(1)[0][0]
    # A rule read from a scan can come out a shade off white; a border that
    # light would not show at all.
    r, g, b = (int(colour[i:i + 2], 16) for i in (0, 2, 4))
    light = r * 0.3 + g * 0.59 + b * 0.11
    if light > 215:
        factor = 215 / light
        colour = "".join(f"{int(v * factor):02X}" for v in (r, g, b))
    return colour, max(0.5, min(2.5, weights[len(weights) // 2] or 0.5))


def _grid(table) -> tuple[list[float], list[float]]:
    x0, y0, x1, y1 = table.bbox
    cols = max(len(row) for row in table.rows)
    widths = list(table.widths) if table.widths and len(table.widths) == cols else [(x1 - x0) / cols] * cols
    heights = list(table.heights) if table.heights and len(table.heights) == len(table.rows) else [(y1 - y0) / len(table.rows)] * len(table.rows)
    xs = [x0]
    for width in widths:
        xs.append(xs[-1] + width)
    ys = [y0]
    for height in heights:
        ys.append(ys[-1] + height)
    return xs, ys


def _cells_from_page(page: fitz.Page, table) -> None:
    """
    The printed look of each cell, read from the page's own text: its runs
    with weight and colour, the line spacing, and how far the text sits from
    the cell's edges. Used when the table reader left the cells plain.
    """
    if not table.rows:
        return
    xs, ys = _grid(table)
    cells: dict[tuple, list] = {}
    for block in page.get_text("dict", flags=TEXT_ONLY_DICT).get("blocks", []):
        for line in block.get("lines", []):
            if line.get("dir", (1, 0)) != (1, 0) and tuple(round(v) for v in line.get("dir", (1, 0))) != (1, 0):
                continue
            x0, y0, x1, y1 = line["bbox"]
            cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
            col = next((i for i in range(len(xs) - 1) if xs[i] <= cx < xs[i + 1]), None)
            row = next((i for i in range(len(ys) - 1) if ys[i] <= cy < ys[i + 1]), None)
            if col is None or row is None:
                continue
            spans = [span for span in line.get("spans", []) if span.get("text", "").strip()]
            if spans:
                cells.setdefault((row, col), []).append((line["bbox"], spans))
    if not cells:
        return
    pitches: list[float] = []
    left_pads: list[float] = []
    top_pads: list[float] = []
    styles: dict = {}
    for (row, col), lines in cells.items():
        lines.sort(key=lambda item: (round(item[0][1]), item[0][0]))
        runs: list[tuple] = []
        for index, (box, spans) in enumerate(lines):
            if index:
                previous = lines[index - 1][0]
                if box[1] - previous[1] > 2:
                    pitches.append(box[1] - previous[1])
                # The printed line break is a space, unless a word was
                # hyphenated across it.
                if not (runs and runs[-1][0].rstrip().endswith(("-", "\u2010", "\u00ad"))):
                    runs.append((" ", False, False, ""))
            for span in sorted(spans, key=lambda item: item["bbox"][0]):
                font = span.get("font", "")
                bold = bool(span.get("flags", 0) & 16) or bool(re.search(r"bold|black|heavy", font, re.I))
                italic = bool(span.get("flags", 0) & 2)
                colour = f"{int(span.get('color', 0)):06X}"
                # Non-breaking spaces would stop the cell from wrapping.
                text = span["text"].replace("\xa0", " ")
                if runs and runs[-1][1:] == (bold, italic, colour) and runs[-1][0] != " ":
                    runs[-1] = (runs[-1][0] + text, bold, italic, colour)
                else:
                    runs.append((text, bold, italic, colour))
        styles[(row, col)] = runs
        left_pads.append(min(box[0] for box, _ in lines) - xs[col])
        top_pads.append(lines[0][0][1] - ys[row])
    if not getattr(table, "styles", None):
        table.styles = styles
    if pitches:
        pitches.sort()
        table._pptx_pitch = pitches[len(pitches) // 2]
    if left_pads:
        left_pads.sort()
        table._pptx_pad = max(1.0, min(10.0, left_pads[len(left_pads) // 2]))
    if top_pads:
        top_pads.sort()
        table._pptx_top = max(0.5, min(8.0, top_pads[len(top_pads) // 4]))


def _is_dark(fill: str) -> bool:
    try:
        r, g, b = int(fill[0:2], 16), int(fill[2:4], 16), int(fill[4:6], 16)
    except (ValueError, IndexError):
        return False
    return r * 0.3 + g * 0.59 + b * 0.11 < 150


def _write_table(slide, table, border, scale: float, dx: float, dy: float, overlay: bool) -> bool:
    """A native PowerPoint table on the PDF table's grid, its cells styled as printed."""
    from lxml import etree
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Emu, Pt

    rows = [list(row) for row in table.rows if row is not None]
    if not rows:
        return False
    cols = max(len(row) for row in rows)
    rows = [row + [""] * (cols - len(row)) for row in rows]
    x0, y0, x1, y1 = table.bbox
    widths = list(table.widths) if table.widths and len(table.widths) == cols else [(x1 - x0) / cols] * cols
    heights = list(table.heights) if table.heights and len(table.heights) == len(rows) else [(y1 - y0) / len(rows)] * len(rows)
    frame = slide.shapes.add_table(
        len(rows), cols,
        Emu(int(round((x0 * scale + dx) * _EMU))), Emu(int(round((y0 * scale + dy) * _EMU))),
        Emu(int(round((x1 - x0) * scale * _EMU))), Emu(int(round((y1 - y0) * scale * _EMU))),
    )
    frame.name = "Table"
    grid = frame.table
    # No theme style: the cells carry the PDF's own fills and rules.
    tbl_pr = grid._tbl.tblPr
    for name in ("firstRow", "bandRow"):
        tbl_pr.set(name, "0")
    style = tbl_pr.find(qn("a:tableStyleId"))
    if style is None:
        style = etree.SubElement(tbl_pr, qn("a:tableStyleId"))
    style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # "No Style, No Grid"
    for index, width in enumerate(widths):
        grid.columns[index].width = Emu(int(round(max(6.0, width) * scale * _EMU)))
    for index, height in enumerate(heights):
        grid.rows[index].height = Emu(int(round(max(4.0, height) * scale * _EMU)))
    size = float(getattr(table, "text_size", 0) or 10.0)
    size = max(6.0, min(28.0, size)) * scale
    family = getattr(table, "text_font", "") or ""
    styles = getattr(table, "styles", None) or {}
    aligns = getattr(table, "aligns", None) or {}
    for ri, row in enumerate(rows):
        for ci, text in enumerate(row):
            cell = grid.cell(ri, ci)
            fill = ""
            if not overlay and ri < len(table.fills) and ci < len(table.fills[ri]):
                fill = (table.fills[ri][ci] or "").upper()
            if fill:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(fill)
            else:
                cell.fill.background()
            _cell_borders(cell, None if overlay else border)
            pad = float(getattr(table, "_pptx_pad", 3.0))
            top = float(getattr(table, "_pptx_top", 1.0))
            cell.margin_left = cell.margin_right = Emu(int(pad * scale * _EMU))
            cell.margin_top = Emu(int(top * scale * _EMU))
            cell.margin_bottom = Emu(int(1 * scale * _EMU))
            # Without the reader's word, a cell reads from its top, as
            # printed tables do; a dark header bar centres its label.
            default = "center" if fill and _is_dark(fill) else "top"
            horizontal, vertical = aligns.get((ri, ci), ("", default))
            cell.vertical_anchor = {"top": MSO_ANCHOR.TOP, "bottom": MSO_ANCHOR.BOTTOM}.get(vertical, MSO_ANCHOR.MIDDLE)
            runs = styles.get((ri, ci)) or [(text or "", False, False, "")]
            arabic = len(_ARABIC.findall(text or "")) >= len(re.findall(r"[A-Za-z]", text or "")) and bool(_ARABIC.search(text or ""))
            frame_text = cell.text_frame
            frame_text.word_wrap = True
            paragraph = frame_text.paragraphs[0]
            for piece, bold, italic, colour in runs:
                for index, part in enumerate(piece.split("\n")):
                    if index:
                        paragraph = frame_text.add_paragraph()
                    if not part:
                        continue
                    run = paragraph.add_run()
                    run.text = _XML_BAD.sub("", part.replace("\xa0", " "))
                    font = run.font
                    font.size = Pt(round(size * 2) / 2)
                    font.bold = bool(bold) or (bool(fill) and _is_dark(fill))
                    font.italic = bool(italic)
                    if colour and len(colour) == 6:
                        font.color.rgb = RGBColor.from_string(colour.upper())
                    elif fill and _is_dark(fill):
                        font.color.rgb = RGBColor(255, 255, 255)
                    if family:
                        font.name = family
                        rpr = run._r.get_or_add_rPr()
                        cs = rpr.find(qn("a:cs"))
                        if cs is None:
                            cs = etree.SubElement(rpr, qn("a:cs"))
                        cs.set("typeface", family)
                    run._r.get_or_add_rPr().set("lang", "ar-SA" if _ARABIC.search(part) else "en-US")
            pitch = getattr(table, "_pptx_pitch", 0.0)
            for paragraph in frame_text.paragraphs:
                if pitch and size * 1.0 <= pitch * scale <= size * 2.2:
                    paragraph.line_spacing = Pt(round(pitch * scale, 1))
                if arabic:
                    paragraph._p.get_or_add_pPr().set("rtl", "1")
                if horizontal == "center" or getattr(table, "centered", False):
                    paragraph.alignment = PP_ALIGN.CENTER
                elif horizontal == "right" or (arabic and horizontal != "left"):
                    paragraph.alignment = PP_ALIGN.RIGHT
                else:
                    paragraph.alignment = PP_ALIGN.LEFT
    for ri, row_spans in enumerate(getattr(table, "spans", None) or []):
        if ri >= len(rows):
            break
        for first, last in row_spans:
            if last > first and last < cols:
                try:
                    grid.cell(ri, first).merge(grid.cell(ri, last))
                except Exception:
                    pass
    return True


def _cell_borders(cell, border) -> None:
    from lxml import etree
    from pptx.oxml.ns import qn

    tc_pr = cell._tc.get_or_add_tcPr()
    for name in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tc_pr.find(qn(name))
        if old is not None:
            tc_pr.remove(old)
    lines = []
    for name in ("lnL", "lnR", "lnT", "lnB"):
        if border is None:
            lines.append(f'<a:{name} xmlns:a="{_A}" w="0"><a:noFill/></a:{name}>')
        else:
            colour, weight = border
            lines.append(
                f'<a:{name} xmlns:a="{_A}" w="{int(round(weight * _EMU))}" cap="flat" cmpd="sng" algn="ctr">'
                f'<a:solidFill><a:srgbClr val="{colour}"/></a:solidFill><a:prstDash val="solid"/></a:{name}>'
            )
    # Borders come before the cell fill in a:tcPr.
    for index, xml in enumerate(lines):
        tc_pr.insert(index, etree.fromstring(xml))


# --------------------------------------------------------------------------
# Grouping lines into text boxes


def _line_edges(line: Line) -> tuple[float, float, float]:
    return line.x0, line.x1, (line.x0 + line.x1) / 2.0


def _same_style(a: Line, b: Line) -> bool:
    if abs(a.size - b.size) > max(0.6, a.size * 0.12):
        return False
    return a.rtl == b.rtl


def _group_lines(lines: list[Line]) -> list[_Group]:
    """
    Lines that form one block: same edge, same size, even spacing.

    A line joins the group above it when it starts at the same edge (the
    left one for English, the right one for Arabic, both sides of a centred
    line), has about the same size, sits one line pitch below the last line
    and nothing else stands between them.
    """
    ordered = sorted(lines, key=lambda line: (line.baseline, line.x0))
    groups: list[_Group] = []
    open_groups: list[_Group] = []
    for line in ordered:
        if not line.text.strip():
            continue
        joined = None
        for group in reversed(open_groups):
            last = group.lines[-1]
            if not _same_style(last, line):
                continue
            gap = line.baseline - last.baseline
            size = max(last.size, line.size)
            if gap <= size * 0.6 or gap > size * 1.9:
                continue
            if len(group.lines) >= 2:
                pitch = group.lines[-1].baseline - group.lines[-2].baseline
                if abs(gap - pitch) > max(1.2, pitch * 0.08):
                    continue
            align = _shared_edge(group, line)
            if align is None:
                continue
            # A line in between (another column) breaks the block.
            if any(
                other is not line and last.baseline < other.baseline < line.baseline
                and other.x0 < max(last.x1, line.x1) and other.x1 > min(last.x0, line.x0)
                for other in ordered
            ):
                continue
            joined = group
            group.align = align
            break
        if joined is None:
            group = _Group([line], "r" if line.rtl else "l", line.rtl)
            groups.append(group)
            open_groups.append(group)
        else:
            joined.lines.append(line)
        # Groups far above stop taking lines.
        open_groups = [g for g in open_groups if line.baseline - g.lines[-1].baseline < 60]
    return groups


def _shared_edge(group: _Group, line: Line) -> str | None:
    tolerance = max(2.5, line.size * 0.25)
    lefts = [item.x0 for item in group.lines]
    rights = [item.x1 for item in group.lines]
    centres = [(item.x0 + item.x1) / 2 for item in group.lines]
    left_ok = all(abs(value - line.x0) <= tolerance for value in lefts)
    right_ok = all(abs(value - line.x1) <= tolerance for value in rights)
    centre_ok = all(abs(value - (line.x0 + line.x1) / 2) <= tolerance for value in centres)
    if line.rtl:
        if right_ok and group.align in ("r",):
            return "r"
        if centre_ok and not right_ok and group.align in ("r", "ctr") and len(group.lines) == 1:
            return "ctr"
        if centre_ok and group.align == "ctr":
            return "ctr"
        return None
    if left_ok and group.align == "l":
        return "l"
    if centre_ok and not left_ok and group.align in ("l", "ctr") and (len(group.lines) == 1 or group.align == "ctr"):
        return "ctr"
    return None


# --------------------------------------------------------------------------
# Writing the slides


def _family(chunk) -> tuple[str, str, bool, bool]:
    try:
        latin, complex_family, bold, italic, _lf, _cf = faithful._resolve(chunk)
        return latin, complex_family, bool(bold), bool(italic)
    except Exception:
        return "Arial", "Arial", bool(chunk.bold), bool(chunk.italic)


def _run_xml(chunk, text: str, size: float, spacing_twips: int, link_id: str = "") -> str:
    latin, complex_family, bold, italic = _family(chunk)
    attributes = [
        f'lang="{"ar-SA" if chunk.rtl else "en-US"}"',
        f'sz="{max(100, int(round(size * 100)))}"',
        f'b="{1 if bold else 0}"',
        f'i="{1 if italic else 0}"',
        'kern="0"',
    ]
    if spacing_twips:
        attributes.append(f'spc="{int(round(spacing_twips * 5))}"')
    if chunk.rise:
        attributes.append(f'baseline="{int(round(chunk.rise / max(size, 1.0) * 100000))}"')
    if chunk.rtl:
        attributes.append('altLang="en-US"')
    parts = [f"<a:r><a:rPr {' '.join(attributes)} dirty=\"0\">"]
    if len(chunk.color) == 6:
        parts.append(f'<a:solidFill><a:srgbClr val="{chunk.color.upper()}"/></a:solidFill>')
    parts.append(f'<a:latin typeface="{escape(latin)}"/>')
    parts.append(f'<a:ea typeface="{escape(latin)}"/>')
    parts.append(f'<a:cs typeface="{escape(complex_family)}"/>')
    if link_id:
        parts.append(f'<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{link_id}"/>')
    parts.append("</a:rPr>")
    parts.append(f"<a:t>{escape(_XML_BAD.sub('', text))}</a:t></a:r>")
    return "".join(parts)


_LEADER = re.compile(r"^[.\u2026\u00b7_\-]{4,}$")
_PAGE_NUMBER = re.compile(r"^[\d\u0660-\u0669ivxlcIVXLC]{1,5}$")


def _leader_last(line: Line) -> None:
    """
    A contents line keeps its page number after the dotted leader.

    Word stores such a line as "title, tab, number" and draws the dots as
    the tab's leader, so the PDF's text order puts the number before the
    dots. Read that way the number would sit next to the title.
    """
    chunks = line.chunks
    if len(chunks) < 3 or not _LEADER.match(chunks[-1].text.strip() or "x"):
        return
    index = len(chunks) - 2
    while index >= 0 and chunks[index].space:
        index -= 1
    if index < 1 or not _PAGE_NUMBER.match(chunks[index].text.strip()):
        return
    number = chunks[index]
    between = [chunk for chunk in chunks[index + 1:-1] if chunk.space]
    line.chunks = chunks[:index] + [chunks[-1]] + between[:1] + [number]
    line.text = "".join(chunk.text for chunk in line.chunks)


def _line_runs(line: Line, link_for: Callable[[float, float, float, float], str], fit: bool = True) -> list[str]:
    fitted = [(0, 100)] * len(line.chunks)
    if fit:
        # Words read from a picture carry rough widths: spacing them out to
        # those widths would pull the letters apart.
        try:
            fitted = faithful._fit(line, 1.0)
        except Exception:
            pass
    runs: list[str] = []
    pending = None
    # Where each chunk sits on the line, to find the link under it.
    xs = _chunk_spans(line)
    for chunk, (spacing, _percent), span in zip(line.chunks, fitted, xs):
        size = faithful._word_size(chunk.size, 1.0)
        link = link_for(span[0], line.y0, span[1], line.y1) if not chunk.space else ""
        key = (chunk.font, chunk.flags, chunk.bold, chunk.italic, chunk.color, chunk.rtl, chunk.rise, size, spacing, link)
        if pending is not None and (pending[0] == key or (chunk.space and pending[0][:8] == key[:8] and pending[0][8] == spacing)):
            pending = (pending[0], pending[1], pending[2] + chunk.text, size, spacing, pending[5])
            continue
        if pending is not None:
            runs.append(_run_xml(pending[1], pending[2], pending[3], pending[4], pending[5]))
        pending = (key, chunk, chunk.text, size, spacing, link)
    if pending is not None:
        runs.append(_run_xml(pending[1], pending[2], pending[3], pending[4], pending[5]))
    return runs


def _chunk_spans(line: Line) -> list[tuple[float, float]]:
    widths = [chunk.width if chunk.width is not None else None for chunk in line.chunks]
    known = sum(w for w in widths if w is not None)
    missing = sum(1 for w in widths if w is None)
    share = max(0.0, (line.x1 - line.x0 - known) / missing) if missing else 0.0
    spans = []
    if line.rtl:
        x = line.x1
        for w in widths:
            w = share if w is None else w
            spans.append((x - w, x))
            x -= w
    else:
        x = line.x0
        for w in widths:
            w = share if w is None else w
            spans.append((x, x + w))
            x += w
    return spans


def _group_box(group: _Group, page_w: float, page_h: float, rules) -> tuple[float, float, float, float, float]:
    """left, top, width, height of the box and the exact line spacing."""
    boxes = [faithful._line_box(line, 1.0, 0.0, 0.0, page_w, page_h, rules)[:4] for line in group.lines]
    heights = [faithful._line_height(line, 1.0) for line in group.lines]
    if len(group.lines) >= 2:
        pitch = (group.lines[-1].baseline - group.lines[0].baseline) / (len(group.lines) - 1)
    else:
        pitch = heights[0]
    pitch = max(pitch, 1.0)
    first = group.lines[0]
    top = first.baseline - _BASELINE_SHARE * pitch
    if group.align == "l":
        left = min(box[0] for box in boxes)
        right = max(box[0] + box[2] for box in boxes)
    elif group.align == "r":
        right = max(box[0] + box[2] for box in boxes)
        left = min(box[0] for box in boxes)
    else:
        centre = sum((line.x0 + line.x1) / 2 for line in group.lines) / len(group.lines)
        half = max(box[2] for box in boxes) / 2 + 1.0
        left, right = centre - half, centre + half
    left = max(0.0, left)
    right = min(page_w, max(right, left + 1.0))
    height = pitch * (len(group.lines) - 1) + max(heights[-1], pitch)
    top = max(0.0, top)
    height = min(height, page_h - top) if page_h - top > 1 else height
    return left, top, right - left, max(height, 1.0), pitch


def _group_xml(group: _Group, ident: int, page_w: float, page_h: float, rules, link_for, scale: float, dx: float, dy: float, fit: bool = True) -> str:
    left, top, width, height, pitch = _group_box(group, page_w, page_h, rules)
    algn = group.align
    paragraphs = []
    for line in group.lines:
        _leader_last(line)
        runs = "".join(_line_runs(line, link_for, fit)) or '<a:endParaRPr lang="en-US"/>'
        size = max((chunk.size for chunk in line.chunks if not chunk.space), default=line.size)
        paragraphs.append(
            f'<a:p><a:pPr algn="{algn}" rtl="{1 if group.rtl else 0}" marL="0" marR="0" indent="0">'
            f'<a:lnSpc><a:spcPts val="{max(100, int(round(pitch * 100)))}"/></a:lnSpc>'
            '<a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft>'
            '<a:buNone/></a:pPr>'
            f"{runs}<a:endParaRPr lang=\"{'ar-SA' if group.rtl else 'en-US'}\" sz=\"{int(round(size * 100))}\" dirty=\"0\"/></a:p>"
        )
    off_x = int(round((left * scale + dx) * _EMU))
    off_y = int(round((top * scale + dy) * _EMU))
    cx = int(round(width * scale * _EMU))
    cy = int(round(height * scale * _EMU))
    name = "Text " + str(ident)
    return (
        f'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="{_A}">'
        f'<p:nvSpPr><p:cNvPr id="{ident}" name="{name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{off_x}" y="{off_y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="t">'
        '<a:noAutofit/></a:bodyPr><a:lstStyle/>'
        f"{''.join(paragraphs)}</p:txBody></p:sp>"
    )


def write_pptx(slides: list[_Slide], target: Path, result: PptxResult) -> None:
    from lxml import etree
    from pptx import Presentation
    from pptx.util import Emu

    if not slides:
        raise PptxError("No pages to write.")
    presentation = Presentation()
    first = slides[0]
    slide_w = max(1.0, first.width)
    slide_h = max(1.0, first.height)
    presentation.slide_width = Emu(int(round(slide_w * _EMU)))
    presentation.slide_height = Emu(int(round(slide_h * _EMU)))
    blank = presentation.slide_layouts[6]
    for record in slides:
        scale = min(slide_w / max(record.width, 1.0), slide_h / max(record.height, 1.0))
        dx = (slide_w - record.width * scale) / 2.0
        dy = (slide_h - record.height * scale) / 2.0
        slide = presentation.slides.add_slide(blank)
        for placeholder in list(slide.placeholders):
            placeholder._element.getparent().remove(placeholder._element)
        if record.background:
            slide.shapes.add_picture(
                io.BytesIO(record.background),
                Emu(int(round(dx * _EMU))),
                Emu(int(round(dy * _EMU))),
                Emu(int(round(record.width * scale * _EMU))),
                Emu(int(round(record.height * scale * _EMU))),
            ).name = "Page background"
        for rect, data in record.pictures:
            try:
                slide.shapes.add_picture(
                    io.BytesIO(data),
                    Emu(int(round((rect.x0 * scale + dx) * _EMU))),
                    Emu(int(round((rect.y0 * scale + dy) * _EMU))),
                    Emu(int(round(rect.width * scale * _EMU))),
                    Emu(int(round(rect.height * scale * _EMU))),
                )
                result.pictures += 1
            except Exception:
                continue
        links: dict[str, str] = {}

        def link_for(x0: float, y0: float, x1: float, y1: float, record=record, slide=slide) -> str:
            cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
            for link in record.links:
                if getattr(link, "kind", "") not in ("uri", "mailto"):
                    continue
                bx0, by0, bx1, by1 = link.bbox
                if bx0 - 1 <= cx <= bx1 + 1 and by0 - 2 <= cy <= by1 + 2:
                    target = link.target
                    if link.kind == "mailto" and not target.lower().startswith("mailto:"):
                        target = "mailto:" + target
                    if target not in links:
                        links[target] = slide.part.relate_to(
                            target,
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                            is_external=True,
                        )
                    return links[target]
            return ""

        for table, border in zip(record.tables, record.borders or [None] * len(record.tables)):
            usable = bool(getattr(table, "rows", None)) and getattr(table, "usable", True)
            try:
                if usable and _write_table(slide, table, border, scale, dx, dy, overlay=record.kind == "scan"):
                    result.tables += 1
                    continue
            except Exception as exc:
                result.notes.append(f"A table could not be written ({exc}).")
            if getattr(table, "fallback_png", b""):
                x0, y0, x1, y1 = table.bbox
                slide.shapes.add_picture(
                    io.BytesIO(table.fallback_png),
                    Emu(int(round((x0 * scale + dx) * _EMU))), Emu(int(round((y0 * scale + dy) * _EMU))),
                    Emu(int(round((x1 - x0) * scale * _EMU))), Emu(int(round((y1 - y0) * scale * _EMU))),
                )
                result.pictures += 1
        tree = slide.shapes._spTree
        ident = 5000
        for group in _group_lines(record.lines):
            ident += 1
            try:
                xml = _group_xml(group, ident, record.width, record.height, None, link_for, scale, dx, dy, fit=record.kind != "scan")
                tree.append(etree.fromstring(xml))
                result.text_boxes += 1
            except Exception as exc:
                result.notes.append(f"A text box could not be written ({exc}).")
        result.slides += 1
        if record.kind == "picture":
            result.picture_slides += 1
        elif record.kind == "scan":
            result.scanned += 1
        elif record.kind == "rebuilt":
            result.rebuilt += 1
        result.notes.extend(record.notes)
    _set_language(presentation, slides)
    presentation.save(str(target))


def _set_language(presentation, slides: list[_Slide]) -> None:
    """Arabic decks open with Arabic proofing, so PowerPoint does not underline every word."""
    arabic = sum(1 for slide in slides for line in slide.lines if line.rtl)
    total = sum(1 for slide in slides for line in slide.lines) or 1
    if arabic / total < 0.5:
        return
    try:
        props = presentation.core_properties
        props.language = "ar-SA"
    except Exception:
        pass


def parse_pages(spec: str, count: int) -> list[int]:
    """'1-3,5' as page indexes from 0; empty means every page."""
    spec = (spec or "").strip()
    if not spec:
        return list(range(count))
    chosen: list[int] = []
    for part in re.split(r"[,،\s]+", spec.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))):
        if not part:
            continue
        match = re.fullmatch(r"(\d+)\s*[-–]\s*(\d+)", part)
        if match:
            start, end = int(match.group(1)), int(match.group(2))
            if start > end:
                start, end = end, start
            chosen.extend(range(start, end + 1))
        elif part.isdigit():
            chosen.append(int(part))
        else:
            raise PptxError(f"نطاق الصفحات غير مفهوم: {part}")
    pages = sorted({number - 1 for number in chosen if 1 <= number <= count})
    if not pages:
        raise PptxError("نطاق الصفحات لا يطابق أي صفحة في الملف.")
    return pages


def convert_pdf_to_pptx(
    source: Path | str,
    target: Path | str,
    password: str = "",
    mode: str = "editable",
    pages: str = "",
    progress: Callable[[int, int], None] | None = None,
) -> PptxResult:
    """Write one slide for each chosen page of the PDF."""
    from core.docx_converter import _FONT

    source, target = Path(source), Path(target)
    # The slides keep the PDF's own fonts, whatever the Word tab chose.
    token = _FONT.set("")
    try:
        return _convert(source, target, password, mode, pages, progress)
    finally:
        _FONT.reset(token)


def _convert(source: Path, target: Path, password: str, mode: str, pages: str, progress) -> PptxResult:
    try:
        document = fitz.open(str(source))
    except Exception as exc:
        raise PptxError(f"تعذّر فتح الملف: {exc}") from exc
    try:
        if document.needs_pass and not document.authenticate(password or ""):
            raise PptxError("الملف محمي بكلمة مرور، وكلمة المرور غير صحيحة.")
        from core.pdf_loader import upright_pages

        upright_pages(document)
        if document.page_count < 1:
            raise PptxError("الملف لا يحتوي على صفحات.")
        chosen = parse_pages(pages, document.page_count)
        result = PptxResult()
        slides: list[_Slide] = []
        for step, index in enumerate(chosen):
            page = document[index]
            slides.append(read_slide(page, index + 1, mode))
            if progress is not None:
                progress(step + 1, len(chosen))
        write_pptx(slides, target, result)
        return result
    finally:
        document.close()
