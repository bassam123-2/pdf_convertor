# -*- coding: utf-8 -*-
"""
Write one PDF page as ordinary, flowing Word content.

The frame writer (html_layout) pins every paragraph in a floating box at its
PDF position. That looks right, but nothing can be edited: a word added to a
line has nowhere to go, Word counts no words, and a box whose font is a
little wider than the PDF's spills over its neighbour.

Here the page is written the way a person would type it:

* Paragraphs follow each other in reading order, with the space above each
  one taken from the PDF.
* Where the page sets two columns side by side (an English column next to
  an Arabic one, say), the columns become the two cells of one borderless
  table row. Each column then wraps inside its own cell and the two can
  never run into each other.
* Tables are real Word tables and pictures are inline pictures.

Nothing here is specific to one document. The only inputs are the blocks a
page was read into and the size of the sheet.
"""

from __future__ import annotations

import re
import unicodedata

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

# A block wider than this share of the sheet belongs to no column.
_SPAN_SHARE = 0.62
# Narrowest empty strip between two columns, in points.
_MIN_GUTTER = 6.0


class _CellHost:
    """Lets the paragraph and table writers add content to a table cell."""

    def __init__(self, cell, document):
        self._cell = cell
        self.styles = document.styles
        self._first = True

    def add_paragraph(self, *args, **kwargs):
        if self._first and self._cell.paragraphs and not self._cell.paragraphs[0].text:
            self._first = False
            return self._cell.paragraphs[0]
        self._first = False
        return self._cell.add_paragraph(*args, **kwargs)

    def add_table(self, rows, cols):
        self._first = False
        return self._cell.add_table(rows, cols)


def _box(block) -> tuple[float, float, float, float]:
    return tuple(float(v) for v in block.bbox)


def _kind(block) -> str:
    name = type(block).__name__
    if name == "TableBlock":
        return "table"
    if name == "ImageBlock":
        return "image"
    return "text"


def find_gutter(blocks: list, page_width: float) -> float | None:
    """
    The x of the empty strip between two side-by-side columns, or None.

    Two text blocks that sit level with each other, one left and one right,
    leave a gap between them. A gutter is an x that lies in the gaps of
    several such pairs, in the middle part of the sheet. A title centred
    across both columns does not hide it: only level pairs are looked at.
    """
    texts = [b for b in blocks if _kind(b) == "text" and (_box(b)[2] - _box(b)[0]) < page_width * _SPAN_SHARE]
    gaps: list[tuple[float, float]] = []
    for i, a in enumerate(texts):
        ax0, ay0, ax1, ay1 = _box(a)
        for b in texts[i + 1:]:
            bx0, by0, bx1, by1 = _box(b)
            level = min(ay1, by1) - max(ay0, by0)
            if level < min(ay1 - ay0, by1 - by0) * 0.5:
                continue
            left, right = (ax1, bx0) if ax1 <= bx0 else (bx1, ax0) if bx1 <= ax0 else (None, None)
            if left is None or right - left < _MIN_GUTTER:
                continue
            gaps.append((left, right))
    if len(gaps) < 2:
        return None
    lo, hi = page_width * 0.2, page_width * 0.8
    best_x, best_votes = None, 0
    for x in range(int(lo), int(hi) + 1):
        votes = sum(1 for left, right in gaps if left <= x <= right)
        if votes > best_votes:
            best_x, best_votes = x, votes
    if best_x is None or best_votes < 2:
        return None
    # Centre the gutter in the strip every voting pair leaves open.
    shared = [(left, right) for left, right in gaps if left <= best_x <= right]
    left = max(l for l, _ in shared)
    right = min(r for _, r in shared)
    gutter = (left + right) / 2.0
    # Each side needs text of its own; a page of one column with a stray
    # side note is not two columns.
    left_side = [b for b in texts if _box(b)[2] <= gutter]
    right_side = [b for b in texts if _box(b)[0] >= gutter]
    if len(left_side) < 2 or len(right_side) < 2:
        return None
    return gutter


def _runs(blocks: list, gutter: float | None, page_width: float) -> list[tuple[str, list]]:
    """
    Cut the page into pieces: ("flow", blocks) or ("columns", [left, right]).

    A block that crosses the gutter ends the column run above it.
    """
    ordered = sorted(blocks, key=lambda b: (_box(b)[1], _box(b)[0]))
    if gutter is None:
        return [("flow", ordered)]
    pieces: list[tuple[str, list]] = []
    left: list = []
    right: list = []

    def flush() -> None:
        nonlocal left, right
        if left and right:
            pieces.append(("columns", [left, right]))
        elif left or right:
            pieces.append(("flow", left or right))
        left, right = [], []

    for block in ordered:
        x0, _y0, x1, _y1 = _box(block)
        if x1 <= gutter + 1.0:
            left.append(block)
        elif x0 >= gutter - 1.0:
            right.append(block)
        else:
            flush()
            pieces.append(("flow", [block]))
    flush()
    merged: list[tuple[str, list]] = []
    for kind, items in pieces:
        if merged and kind == "flow" and merged[-1][0] == "flow":
            merged[-1][1].extend(items)
        else:
            merged.append((kind, items))
    return merged


def _gaps(blocks: list, top: float | None = None) -> None:
    """Space above each block: its distance from the one before, in points."""
    previous_bottom = top
    for block in blocks:
        x0, y0, x1, y1 = _box(block)
        if previous_bottom is not None and hasattr(block, "gap_before"):
            size = float(getattr(block, "size", 11) or 11)
            # Ordinary line spacing is already in the paragraph; only extra room counts.
            block.gap_before = max(0.0, min(36.0, y0 - previous_bottom - size * 0.35))
        previous_bottom = y1


def _latin(text: str) -> bool:
    arabic = len(re.findall(r"[؀-ۿ]", text or ""))
    latin = len(re.findall(r"[A-Za-z]", text or ""))
    return latin > arabic


def write_paragraph(host, block, conv) -> None:
    """One text block as one paragraph, in the direction of its own letters."""
    text = conv._clean_flow_text(block.text or "")
    # A line of nothing but marks (a stray shadda or tanween) is not text.
    if not text or not re.search(r"[0-9A-Za-z\u0621-\u064A\u0660-\u0669\u0671-\u06D3]", text):
        return
    paragraph = host.add_paragraph()
    paragraph.style = host.styles["Normal"]
    english = _latin(text)
    if english:
        conv._set_paragraph_ltr(paragraph)
        if block.align == "center":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif block.align == "right":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif block.align == "justify":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    else:
        conv._set_paragraph_rtl(paragraph, text)
        conv._set_block_align(paragraph, block.align)
    heading = block.kind == "heading" or block.role in {"title", "subtitle"}
    size = min(max(float(block.size or 11), 7.0), 28.0 if block.role else 18.0)
    size *= _width_factor(text, getattr(block, "font", "") or "")
    from core.docx_converter import _FONT

    from core.docx_converter import auto_fonts, written_family

    # A fixed family for the whole file wins over the PDF's own family.
    if auto_fonts():
        family = written_family(getattr(block, "font", "") or "", text)
    else:
        family = "" if _FONT.get() else (getattr(block, "font", "") or "")
    styled = list(getattr(block, "runs", None) or [])
    if styled and english:
        # A bold lead-in or a coloured word keeps its own style.
        pieces = [(re.sub(r"\s+", " ", piece), bool(bold), colour) for piece, bold, colour in styled]
        if re.sub(r"\s+", "", "".join(piece for piece, _b, _c in pieces)) != re.sub(r"\s+", "", text):
            pieces = [(text, bool(block.bold), "")]
    else:
        pieces = [(text, bool(block.bold), "")]
    for index, (piece, piece_bold, piece_colour) in enumerate(pieces):
        if index == 0:
            piece = piece.lstrip()
        if index == len(pieces) - 1:
            piece = piece.rstrip()
        if piece:
            _write_runs(paragraph, piece, size, piece_bold or heading, piece_colour or getattr(block, "color", ""), conv, family)
    paragraph.paragraph_format.space_before = Pt(max(0.0, float(block.gap_before or 0.0)))
    paragraph.paragraph_format.space_after = Pt(0)
    indent = float(getattr(block, "indent", 0.0) or 0.0)
    hanging = float(getattr(block, "hanging", 0.0) or 0.0)
    if english and block.align not in {"center", "right"}:
        if hanging > 0:
            # A numbered item: its lines start under its text, the number
            # hangs to the left, where the page set it.
            margin = float(getattr(block, "list_margin", 0.0) or 0.0)
            paragraph.paragraph_format.left_indent = Pt(margin + hanging)
            paragraph.paragraph_format.first_line_indent = Pt(-hanging)
        elif indent > 0:
            paragraph.paragraph_format.left_indent = Pt(indent)
    pitch = getattr(block, "pitch_ratio", None)
    if pitch:
        # The PDF's own baseline distance, never tighter than the letters need.
        from docx.enum.text import WD_LINE_SPACING

        paragraph.paragraph_format.line_spacing = Pt(max(size * 1.2, size * pitch))
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    else:
        paragraph.paragraph_format.line_spacing = 1.0
    if block.fill:
        conv._shade_box(paragraph._p.get_or_add_pPr(), block.fill)


def _write_runs(paragraph, text: str, size: float, bold: bool, colour: str, conv, family: str = "") -> None:
    """One styled piece of a paragraph, split where the script changes."""
    for part in _split_scripts(text):
        run = paragraph.add_run(part)
        conv._set_run_font(run, size, bool(bold), part)
        if family:
            fonts = run._element.get_or_add_rPr().find(qn("w:rFonts"))
            if fonts is not None:
                for slot in ("w:ascii", "w:hAnsi", "w:cs"):
                    fonts.set(qn(slot), family)
        if colour:
            try:
                from docx.shared import RGBColor

                run.font.color.rgb = RGBColor.from_string(colour.lstrip("#").upper()[:6])
            except Exception:
                pass


def _split_scripts(text: str) -> list[str]:
    """
    Latin stretches as runs of their own inside an Arabic line.

    Word picks the complex-script font and direction per run, so a run that
    mixes both would draw its Latin words with the Arabic settings. Only
    stretches with Latin letters are cut out; digits, spaces and punctuation
    stay with the Arabic around them so the line keeps its order.
    """
    if not re.search(r"[\u0600-\u06FF]", text) or not re.search(r"[A-Za-z]", text):
        return [text]
    pieces = re.split(r"([A-Za-z][A-Za-z0-9 .,'’&/:%-]*[A-Za-z0-9.%]|[A-Za-z])", text)
    return [piece for piece in pieces if piece] or [text]


def _write_blocks(host, blocks: list, width_pt: float, height_pt: float, document, conv, counts: dict) -> None:
    from docx.shared import Emu

    blocks = conv_merge(blocks)
    _gaps(blocks)
    previous_kind = ""
    for block in blocks:
        kind = _kind(block)
        if kind == "table" and previous_kind == "table":
            # Two tables back to back become one in Word (and the second's
            # widths then bend the first): a hairline paragraph keeps them apart.
            from docx.shared import Pt as _Pt

            spacer = host.add_paragraph()
            spacer.paragraph_format.space_before = _Pt(0)
            spacer.paragraph_format.space_after = _Pt(0)
            spacer.paragraph_format.line_spacing = _Pt(1)
        previous_kind = kind
        source = str(getattr(block, "font", "") or getattr(block, "text_font", "") or "")
        token = conv.SOURCE_FONT.set(source)
        try:
            if kind == "table":
                conv._add_table(host, block, int(width_pt * 12700), height_pt)
                counts["tables"] = counts.get("tables", 0) + 1
            elif kind == "image":
                if getattr(block, "data", None) and write_image(host, block, width_pt, height_pt):
                    counts["images"] = counts.get("images", 0) + 1
            elif block.role == "toc" and block.toc_page:
                conv._add_text(host, block, width_pt)
                counts["paragraphs"] = counts.get("paragraphs", 0) + 1
            else:
                write_paragraph(host, block, conv)
                key = "headings" if block.kind == "heading" else "paragraphs"
                counts[key] = counts.get(key, 0) + 1
        finally:
            conv.SOURCE_FONT.reset(token)


def write_image(host, block, width_pt: float, height_pt: float) -> bool:
    """
    One picture as an inline picture in its own paragraph.

    It keeps its PDF size, shrunk only to fit the column (or the page) it
    sits in, and is placed left, centred or right as it was in the PDF.
    Inline, it moves with the text around it and works the same inside a
    table cell as on the page.
    """
    from io import BytesIO

    from docx.shared import Emu

    width = float(block.width or (_box(block)[2] - _box(block)[0]))
    height = float(block.height or (_box(block)[3] - _box(block)[1]))
    if width <= 0 or height <= 0:
        return False
    scale = min(1.0, max(1.0, width_pt) / width, max(1.0, height_pt * 0.85) / height)
    width, height = width * scale, height * scale
    if width < 8 or height < 8:
        return False
    paragraph = host.add_paragraph()
    paragraph.style = host.styles["Normal"]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(max(0.0, float(getattr(block, "gap_before", 0.0) or 0.0)))
    paragraph.paragraph_format.space_after = Pt(0)
    try:
        paragraph.add_run().add_picture(BytesIO(block.data), width=Emu(int(width * 12700)))
    except Exception:
        paragraph._p.getparent().remove(paragraph._p)
        return False
    return True


def conv_merge(blocks: list) -> list:
    """Join consecutive lines of one paragraph (shared with the frame writer)."""
    from core.html_layout import merge_paragraphs

    merged = merge_paragraphs(blocks)
    texts = [b for b in merged if _kind(b) == "text"]
    if texts:
        left = min(_box(b)[0] for b in texts)
        for block in texts:
            if getattr(block, "hanging", 0.0):
                # How far the item's number sits in from the text column.
                inset = _box(block)[0] - left
                block.list_margin = inset if 2.0 <= inset <= 40.0 else 0.0
    return merged


def _column_table(document, conv, widths_pt: list[float]):
    table = document.add_table(rows=1, cols=len(widths_pt))
    table.autofit = False
    conv._set_table_borders(table, show=False)
    properties = table._tbl.tblPr
    width = OxmlElement("w:tblW")
    width.set(qn("w:w"), str(int(sum(widths_pt) * 20)))
    width.set(qn("w:type"), "dxa")
    old = properties.find(qn("w:tblW"))
    if old is not None:
        properties.remove(old)
    properties.append(width)
    for old_layout in properties.findall(qn("w:tblLayout")):
        properties.remove(old_layout)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    properties.append(layout)
    # Cells are in printed order, left to right. Say so: in a right-to-left
    # section a table without this may be laid out mirrored.
    visual = OxmlElement("w:bidiVisual")
    visual.set(qn("w:val"), "0")
    properties.append(visual)
    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for node, value in zip(grid.findall(qn("w:gridCol")), widths_pt):
            node.set(qn("w:w"), str(int(value * 20)))
    for cell, value in zip(table.rows[0].cells, widths_pt):
        conv._set_cell_width(cell, int(value * 20))
    conv._pad_table_cells(table, 80, 0)
    from core.faithful import _order_tbl_pr

    _order_tbl_pr(properties)
    return table


def write_flow_page(document, blocks: list, page_width: float, page_height: float, counts: dict, header_bottom: float = 0.0) -> None:
    """Write one page's blocks as flowing paragraphs, column tables, tables and pictures."""
    from core import docx_converter as conv

    section = document.sections[-1]
    content_pt = (int(section.page_width) - int(section.left_margin) - int(section.right_margin)) / 12700.0
    content_pt = max(120.0, content_pt)
    height_pt = (int(section.page_height) - int(section.top_margin) - int(section.bottom_margin)) / 12700.0
    # The running footer is written by the section; leave its lines out here.
    body = [b for b in blocks if _kind(b) == "table" or _box(b)[1] < page_height * 0.92]
    # Pictures inside the running header band are already in the Word header.
    if header_bottom > 0:
        body = [b for b in body if not (_kind(b) == "image" and _box(b)[3] <= header_bottom + 4)]
    body, marks = _margin_marks(body, page_width)
    # Where this page's paragraphs begin (new ones go in before the
    # closing section properties).
    start = len(document.element.body) - (1 if len(document.element.body) and document.element.body[-1].tag == qn("w:sectPr") else 0)
    gutter = find_gutter(body, page_width)
    for kind, items in _runs(body, gutter, page_width):
        if kind == "flow":
            _write_blocks(document, items, content_pt, height_pt, document, conv, counts)
            continue
        left, right = items
        left_edge = min(_box(b)[0] for b in left)
        right_edge = max(_box(b)[2] for b in right)
        span = max(1.0, right_edge - left_edge)
        share = min(0.8, max(0.2, (gutter - left_edge) / span))
        widths = [content_pt * share, content_pt * (1.0 - share)]
        table = _column_table(document, conv, widths)
        cells = table.rows[0].cells
        for cell, side, width in zip(cells, (left, right), widths):
            _write_blocks(_CellHost(cell, document), side, width - 8.0, height_pt, document, conv, counts)
        counts["column_tables"] = counts.get("column_tables", 0) + 1
    if marks:
        _float_marks(document, start, marks, counts)


def _margin_marks(blocks: list, page_width: float) -> tuple[list, list]:
    """
    Small pictures in the page margin, beside the text column: initials or
    a stamp a signer put beside each page. In the flow they would sit in a
    paragraph of their own, mid-page, and push the text aside; they float
    where the page has them instead.
    """
    texts = sorted(_box(b) for b in blocks if _kind(b) == "text")
    if len(texts) < 3:
        floating = [b for b in blocks if getattr(b, "floating", False)]
        return [b for b in blocks if b not in floating], floating
    lefts = sorted(box[0] for box in texts)
    rights = sorted(box[2] for box in texts)
    left = lefts[len(lefts) // 10]
    right = rights[-1 - len(rights) // 10]
    kept, marks = [], []
    for block in blocks:
        if _kind(block) == "image" and getattr(block, "data", None):
            x0, _y0, x1, _y1 = _box(block)
            if getattr(block, "floating", False):
                marks.append(block)
                continue
            if x1 - x0 <= page_width * 0.15 and (x0 >= right - 4.0 or x1 <= left + 4.0):
                marks.append(block)
                continue
        kept.append(block)
    return kept, marks


def _float_marks(document, start: int, marks: list, counts: dict) -> None:
    """The margin marks, floating at their place on the page, over nothing."""
    from io import BytesIO

    from docx.shared import Emu
    from docx.text.paragraph import Paragraph

    from core.html_layout import _float_drawing

    body = document.element.body
    host = None
    for element in list(body)[start:]:
        if element.tag == qn("w:p"):
            host = Paragraph(element, document._body)
            break
    if host is None:
        host = document.add_paragraph()
    for block in marks:
        x0, y0, x1, y1 = _box(block)
        try:
            run = host.add_run()
            run.add_picture(BytesIO(block.data), width=Emu(int((x1 - x0) * 12700)))
            _float_drawing(run, x0, y0, x1 - x0, y1 - y0, False)
            counts["images"] = counts.get("images", 0) + 1
        except Exception:
            continue


def _rule_ink(page, box) -> tuple[str, float]:
    """
    The colour and weight of the thin lines a table is drawn with, as six
    hex digits and points; ("", 0) when the table has no such lines.
    """
    from collections import Counter

    try:
        from core.table_rebuild import visible_drawings

        drawings = visible_drawings(page)
    except Exception:
        return "", 0.0
    inks: Counter = Counter()
    weights: list[float] = []
    for drawing in drawings:
        rect = drawing.get("rect")
        if rect is None:
            continue
        if not (box[0] - 3 <= float(rect.x0) and float(rect.x1) <= box[2] + 3 and box[1] - 3 <= float(rect.y0) and float(rect.y1) <= box[3] + 3):
            continue
        thin = min(float(rect.width), float(rect.height))
        if drawing.get("type") == "f" and drawing.get("fill") is not None and thin <= 2.0:
            ink, weight = drawing.get("fill"), thin
        elif drawing.get("color") is not None and drawing.get("type") in {"s", "fs"}:
            ink, weight = drawing.get("color"), float(drawing.get("width") or 0.5)
        else:
            continue
        try:
            colour = "".join(f"{int(round(float(v) * 255)):02X}" for v in list(ink)[:3])
        except (TypeError, ValueError):
            continue
        inks[colour] += 1
        weights.append(weight)
    if not inks:
        return "", 0.0
    weights.sort()
    return inks.most_common(1)[0][0], max(0.25, min(3.0, weights[len(weights) // 2]))


def blocks_from_faithful(page, payload) -> list:
    """
    Paragraph, table and picture blocks from a faithful page reading.

    Each line becomes a one-line text block; the writer joins lines into
    paragraphs per column. Tables keep their rows and column widths. Every
    embedded picture smaller than the sheet is cut out at its PDF box.
    """
    import fitz

    from core.docx_converter import ImageBlock, TableBlock, TextBlock

    blocks: list = []
    table_boxes = []
    picture_boxes = []
    for table in getattr(payload, "tables", None) or []:
        rows = [list(row) for row in (getattr(table, "rows", None) or [])]
        if not rows:
            continue
        box = tuple(float(v) for v in table.bbox)
        if getattr(table, "fallback_png", None) and not getattr(table, "usable", True):
            # Kept as its picture: only words printed on the picture belong
            # to it, not a caption just under it.
            picture_boxes.append(box)
            blocks.append(ImageBlock(box, table.fallback_png, box[2] - box[0], box[3] - box[1], "center"))
            continue
        table_boxes.append(box)
        sizes = sorted(
            float(line.size) for line in payload.lines
            if box[0] <= (line.x0 + line.x1) / 2 <= box[2] and box[1] <= (line.y0 + line.y1) / 2 <= box[3]
        ) or sorted(float(s) for s in _sizes_in(page, box))
        block = TableBlock(
            bbox=box,
            rows=rows,
            fills=[list(row) for row in (getattr(table, "fills", None) or [])],
            widths=list(getattr(table, "widths", None) or []),
            rules=bool(getattr(table, "rules", True)),
            spans=[list(row) for row in (getattr(table, "spans", None) or [])],
            images=list(getattr(table, "images", None) or []),
            images_below=set(getattr(table, "images_below", None) or ()),
            styles=dict(getattr(table, "styles", None) or {}),
            centered=bool(getattr(table, "centered", False)),
            aligns=dict(getattr(table, "aligns", None) or {}),
        )
        block.rule_edges = getattr(table, "rule_edges", "") or ""
        if getattr(table, "kind", "") == "vector" and block.rules or block.rule_edges:
            block.rule_color, block.rule_weight = _rule_ink(page, box)
        if sizes:
            # The cells' own type size (the writer starts from 11 pt), set
            # smaller when the output font is wider than the PDF's.
            block.fit_scale = max(0.7, min(1.6, sizes[len(sizes) // 2] / 11.0))
            block.text_font = getattr(table, "text_font", "") or ""
        blocks.append(block)

    def inside_table(line) -> bool:
        # A cell's first line can start a little above the drawn cell.
        cx, cy = (line.x0 + line.x1) / 2.0, (line.y0 + line.y1) / 2.0
        reach = max(4.0, (line.y1 - line.y0) * 0.8)
        if any(b[0] <= cx <= b[2] and b[1] <= cy <= b[3] for b in picture_boxes):
            return True
        return any(b[0] - 2 <= cx <= b[2] + 2 and b[1] - reach <= cy <= b[3] + reach for b in table_boxes)

    for line in payload.lines:
        if not (line.text or "").strip() or inside_table(line):
            continue
        if all(unicodedata.category(char) == "Mn" or char.isspace() for char in line.text):
            # A lone tanween Word set apart from its word is not a line.
            continue
        chunks = [c for c in (line.chunks or []) if (c.text or "").strip()]
        weight = sum(len(c.text) for c in chunks) or 1
        bold = sum(len(c.text) for c in chunks if c.bold) >= weight * 0.6
        color = ""
        if chunks:
            painted = [c.color for c in chunks if c.color and c.color.lstrip("#").lower() not in {"000000", "000"}]
            if len(painted) >= len(chunks) * 0.6:
                color = painted[0]
        from core.docx_converter import _toc_entry

        entry = _toc_entry(line.text) if re.search(r"\.{4,}|…{2,}", line.text or "") else None
        block = TextBlock(
            kind="heading" if bold and len(line.text) < 90 else "paragraph",
            bbox=(line.x0, line.y0, line.x1, line.y1),
            text=line.text,
            size=float(line.size or 11),
            bold=bold,
            align="right" if line.rtl else "left",
            color=color,
        )
        # The PDF's own family (Times New Roman, Calibri ...), so the Word
        # line takes about the room it took in the PDF.
        fonts: dict[str, int] = {}
        for chunk in chunks:
            if chunk.font:
                # Letters only: a contents line's dots may be set in another
                # font (Garamond) and outnumber the title's letters.
                letters = sum(1 for char in chunk.text if char.isalnum())
                fonts[chunk.font] = fonts.get(chunk.font, 0) + letters
        fonts = {name: count for name, count in fonts.items() if count}
        if fonts:
            from core.font_catalog import _spaced

            block.font = _spaced(max(fonts, key=fonts.get))
        styled = _styled_runs(chunks)
        if styled:
            block.runs = styled
        if entry:
            # A contents line: title, dotted leader, page number at the far end.
            block.role = "toc"
            block.text, block.toc_page = entry
        if color and _light(color):
            # White letters on a coloured banner: without the banner they
            # vanish on white paper, so the banner's colour goes behind them.
            under = _colour_under(page, (line.x0, line.y0, line.x1, line.y1))
            if under and not _light(under):
                block.fill = under
            else:
                block.color = ""
        blocks.append(block)

    page_area = float(page.rect.width * page.rect.height) or 1.0
    try:
        infos = page.get_image_info(xrefs=True) or []
    except Exception:
        infos = []
    for info in infos:
        box = info.get("bbox")
        if not box:
            continue
        rect = fitz.Rect(box) & page.rect
        if rect.is_empty or rect.width < 12 or rect.height < 12:
            continue
        if rect.get_area() / page_area > 0.85:
            continue  # a page-sized backdrop or scan, not a figure
        # A picture a table was read from is replaced by that table; a
        # small one in one of its cells (a signature, a stamp) goes into
        # that cell.
        if any((fitz.Rect(t) & rect).get_area() >= rect.get_area() * 0.6 for t in table_boxes + picture_boxes):
            _into_cell(page, blocks, info, rect)
            continue
        if _decoration(page, tuple(float(v) for v in box)):
            continue  # page decoration under the text: the flow has no backdrop
        if int(info.get("width") or 99) <= 4 or int(info.get("height") or 99) <= 4:
            continue  # a stretched strip of pixels: a gradient or a rule
        # The picture itself, with its transparency, not a cut-out of the
        # page: a cut-out would carry the words printed over it a second time.
        data = None
        xref = int(info.get("xref") or 0)
        if xref:
            try:
                from core.docx_converter import _image_bytes, _pale_image

                data = _image_bytes(page, xref)
                if data and _pale_image(data):
                    continue  # a faint watermark: decoration
            except Exception:
                data = None
        if not data:
            try:
                pixmap = page.get_pixmap(matrix=fitz.Matrix(2, 2), clip=rect, alpha=False)
                data = pixmap.tobytes("png")
            except Exception:
                continue
        blocks.append(ImageBlock((rect.x0, rect.y0, rect.x1, rect.y1), data, rect.width, rect.height, "center"))
    blocks = _vector_figures(page, blocks)
    blocks = _banner_rows(page, blocks)
    blocks = _media_rows(page, blocks)
    _line_pitch(blocks)
    _set_alignment(blocks, float(page.rect.width))
    return blocks


def _styled_runs(chunks: list) -> list:
    """
    The line's text in pieces of one weight and colour, when it mixes them
    (a bold lead-in, a coloured word); empty for a line in one style.
    """
    spaced = any(not (chunk.text or "").strip() for chunk in chunks)
    pieces: list[list] = []
    for chunk in chunks:
        text = chunk.text or ""
        colour = (chunk.color or "").lstrip("#").upper()
        colour = "" if colour in {"", "000000", "000"} else colour
        bold = bool(chunk.bold)
        if not text.strip() and pieces:
            pieces[-1][0] += text  # a space goes with the words before it
            continue
        joint = "" if spaced or not pieces else " "
        if pieces and (pieces[-1][1], pieces[-1][2]) == (bold, colour):
            pieces[-1][0] += joint + text
        else:
            if pieces:
                pieces[-1][0] += joint
            pieces.append([text, bold, colour])
    pieces = [piece for piece in pieces if piece[0]]
    if len(pieces) < 2:
        return []
    return [(re.sub(r"\s+", " ", text), bold, colour) for text, bold, colour in pieces]


def _banner_rows(page, blocks: list) -> list:
    """
    A coloured bar across the page with a logo and words on it (a letter's
    masthead, a report's title bar) becomes one shaded row of cells.

    Written one under another, the logo, the name and the tagline would
    leave the bar and stack down the page. A borderless row in the bar's
    colour keeps them side by side, on the bar, and editable.
    """
    import fitz

    from core.docx_converter import TableBlock
    from core.table_rebuild import visible_drawings

    width = float(page.rect.width)
    bars = []
    for drawing in visible_drawings(page):
        rect = drawing.get("rect")
        fill = drawing.get("fill")
        if rect is None or not fill or len(fill) < 3:
            continue
        colour = "".join(f"{int(round(max(0.0, min(1.0, c)) * 255)):02X}" for c in fill[:3])
        if _light(colour):
            continue
        if rect.width < 60 or not (12 <= rect.height <= 140):
            continue
        bars.append((fitz.Rect(rect), colour))
    if not bars:
        return blocks
    kept = list(blocks)
    for bar, colour in bars:
        inside = [
            b for b in kept
            if _kind(b) in {"text", "image"}
            and bar.contains(fitz.Point((_box(b)[0] + _box(b)[2]) / 2, (_box(b)[1] + _box(b)[3]) / 2))
        ]
        texts = [b for b in inside if _kind(b) == "text"]
        if not texts or any(len((b.text or "")) > 80 for b in texts):
            continue
        # A bar across the page carries a masthead (two or more items); a
        # shorter bar is a label set on its own colour ("December 14th").
        wide = bar.width >= width * 0.6
        if wide and len(inside) < 2:
            continue
        if not wide:
            # One line of words on the bar ("December", "14th", "2026").
            middles = [(_box(b)[1] + _box(b)[3]) / 2 for b in inside]
            if len(texts) != len(inside) or bar.width > width * 0.7 or max(middles) - min(middles) > 6:
                continue
            inside = [_merged_line(inside)]
            texts = inside
        # Items a clear gap apart are cells; a logo is a cell of its own.
        inside.sort(key=lambda b: _box(b)[0])
        cells: list[list] = []
        overlap = False
        for block in inside:
            reach = max(_box(b)[2] for b in cells[-1]) if cells else 0.0
            if cells and _box(block)[0] < reach - 2.0 and (_kind(block) != "text" or _kind(cells[-1][-1]) != "text"):
                # A mark over the words (a sign the reader kept as a
                # picture): the bar is no row of cells.
                overlap = True
                break
            if cells and _kind(block) == "text" and _kind(cells[-1][-1]) == "text" and _box(block)[0] - reach < 24:
                cells[-1].append(block)
            else:
                cells.append([block])
        if overlap or (wide and len(cells) < 2):
            continue
        edges = [bar.x0]
        for left, right in zip(cells, cells[1:]):
            edges.append((max(_box(b)[2] for b in left) + min(_box(b)[0] for b in right)) / 2)
        edges.append(bar.x1)
        if any(edges[i + 1] - edges[i] < 4.0 for i in range(len(edges) - 1)):
            continue
        row: list[str] = []
        styles: dict = {}
        aligns: dict = {}
        images = []
        sizes = []
        for column, cell in enumerate(cells):
            aligns[(0, column)] = ("left", "center")
            if _kind(cell[0]) == "image":
                image = cell[0]
                x0, y0, x1, y1 = _box(image)
                images.append((0, column, image.data, x1 - x0, y1 - y0))
                row.append("")
                continue
            cell.sort(key=lambda b: (_box(b)[1], _box(b)[0]))
            runs = []
            for index, block in enumerate(cell):
                if index:
                    runs.append(("\n" if _box(block)[1] >= _box(cell[index - 1])[3] - 1 else " ", False, False, ""))
                runs.append(((block.text or "").strip(), bool(block.bold), False, getattr(block, "color", "") or "FFFFFF"))
                sizes.append(float(block.size or 10))
            styles[(0, column)] = runs
            row.append("".join(text for text, *_rest in runs))
            if column == len(cells) - 1 and bar.x1 - max(_box(b)[2] for b in cell) < bar.width * 0.15:
                aligns[(0, column)] = ("right", "center")
        block = TableBlock(
            (bar.x0, bar.y0, bar.x1, bar.y1),
            [row],
            [[colour] * len(row)],
            widths=[edges[i + 1] - edges[i] for i in range(len(row))],
            rules=False,
            images=images,
            styles=styles,
            aligns=aligns,
        )
        if sizes:
            sizes.sort()
            block.fit_scale = max(0.6, min(1.6, sizes[len(sizes) // 2] / 11.0))
        block.grow = True
        block.min_heights = [bar.height]
        if not wide:
            block.natural_width = bar.width
        kept = [b for b in kept if b not in inside]
        kept.append(block)
    kept.sort(key=lambda b: (_box(b)[1], -_box(b)[2]))
    return kept


def _merged_line(blocks: list):
    """Pieces of one printed line as one text block, left to right."""
    import copy

    ordered = sorted(blocks, key=lambda b: _box(b)[0])
    merged = copy.copy(ordered[0])
    merged.text = " ".join((b.text or "").strip() for b in ordered if (b.text or "").strip())
    merged.bbox = (min(_box(b)[0] for b in ordered), min(_box(b)[1] for b in ordered),
                   max(_box(b)[2] for b in ordered), max(_box(b)[3] for b in ordered))
    return merged


def _media_rows(page, blocks: list) -> list:
    """
    A picture with its text beside it (a news item, a profile, a product)
    becomes one row of two cells: the picture in one, the text in the other.

    The flow writes blocks one under another, so the picture would land
    above its text and the page would grow. A borderless two-cell row keeps
    them side by side as printed, and both stay editable.
    """
    from core.docx_converter import TableBlock

    width = float(page.rect.width)
    texts = [b for b in blocks if _kind(b) == "text" and getattr(b, "role", "") != "toc"]
    used: set[int] = set()
    rows = []
    for image in [b for b in blocks if _kind(b) == "image"]:
        ix0, iy0, ix1, iy1 = _box(image)
        if not (60 <= ix1 - ix0 <= width * 0.45 and iy1 - iy0 >= 40):
            continue
        beside = []
        for block in texts:
            if id(block) in used:
                continue
            x0, y0, x1, y1 = _box(block)
            middle = (y0 + y1) / 2
            if not (iy0 - 12 <= middle <= iy1 + 4):
                continue
            if min(x1, ix1) - max(x0, ix0) > 2:
                continue  # over or under the picture, not beside it
            beside.append(block)
        if not beside:
            continue
        left = [b for b in beside if _box(b)[2] <= ix0 + 2]
        right = [b for b in beside if _box(b)[0] >= ix1 - 2]
        side = right if len(right) >= len(left) else left
        if len(side) < 2 or sum(len(getattr(b, "text", "") or "") for b in side) < 40:
            continue
        side.sort(key=lambda b: _box(b)[1])
        # Lines of one paragraph are joined; a gap, a change of weight or
        # size starts the next one.
        runs: list[tuple] = []
        plain: list[str] = []
        previous = None
        for block in side:
            text = (block.text or "").strip()
            if not text:
                continue
            if previous is not None:
                gap = _box(block)[1] - _box(previous)[3]
                new = gap > float(previous.size or 10) * 0.9 or bool(block.bold) != bool(previous.bold) or abs(float(block.size or 10) - float(previous.size or 10)) > 1.5
                runs.append(("\n" if new else " ", False, False, ""))
                plain.append("\n" if new else " ")
            runs.append((text, bool(block.bold) or getattr(block, "kind", "") == "heading", False, getattr(block, "color", "") or ""))
            plain.append(text)
            previous = block
        tx0 = min(_box(b)[0] for b in side)
        tx1 = max(_box(b)[2] for b in side)
        ty0 = min(_box(b)[1] for b in side)
        ty1 = max(_box(b)[3] for b in side)
        box = (min(ix0, tx0), min(iy0, ty0), max(ix1, tx1), max(iy1, ty1))
        picture_first = ix0 < tx0
        text_cell = "".join(plain)
        cells = ["", text_cell] if picture_first else [text_cell, ""]
        picture_col = 0 if picture_first else 1
        gap = (tx0 - ix1) if picture_first else (ix0 - tx1)
        widths = [ix1 - ix0 + max(0.0, gap), tx1 - tx0] if picture_first else [tx1 - tx0, ix1 - ix0 + max(0.0, gap)]
        sizes = sorted(float(b.size or 10) for b in side)
        row = TableBlock(
            box,
            [cells],
            [["", ""]],
            widths=widths,
            rules=False,
            images=[(0, picture_col, image.data, ix1 - ix0, iy1 - iy0)],
            styles={(0, 1 - picture_col): runs},
            aligns={(0, 1 - picture_col): ("", "top"), (0, picture_col): ("center", "top")},
        )
        row.fit_scale = max(0.6, min(1.6, sizes[len(sizes) // 2] / 11.0))
        rows.append((image, side, row))
        used.update(id(b) for b in side)
    if not rows:
        return blocks
    drop = {id(image) for image, _side, _row in rows} | used
    kept = [b for b in blocks if id(b) not in drop]
    kept.extend(row for _image, _side, row in rows)
    kept.sort(key=lambda b: (_box(b)[1], -_box(b)[2]))
    return kept


def _into_cell(page, blocks: list, info: dict, rect) -> bool:
    """
    A small picture over a table (a signature across its rows, a stamp):
    it floats over the table where the page has it, as the margin marks do.
    The rows keep their printed depth, so it lands on its rows.
    """
    import fitz

    from core.docx_converter import ImageBlock

    middle = fitz.Point((rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2)
    for block in blocks:
        if _kind(block) != "table" or not fitz.Rect(block.bbox).contains(middle):
            continue
        if rect.get_area() > fitz.Rect(block.bbox).get_area() * 0.3:
            return False
        data = None
        xref = int(info.get("xref") or 0)
        try:
            if xref:
                from core.docx_converter import _image_bytes

                data = _image_bytes(page, xref)
            if not data:
                data = page.get_pixmap(matrix=fitz.Matrix(3, 3), clip=rect, alpha=False).tobytes("png")
        except Exception:
            return False
        mark = ImageBlock((rect.x0, rect.y0, rect.x1, rect.y1), data, rect.width, rect.height, "center")
        mark.floating = True
        blocks.append(mark)
        return True
    return False


def _vector_figures(page, blocks: list) -> list:
    """
    Keep a drawn infographic (coloured shapes with white words in them) as
    one picture, as printed.

    The flow writes no vector shapes, so words printed on coloured shapes
    would come out as loose coloured bars. Several light-coloured lines on
    a dark ground that sit inside large filled shapes make a figure: the
    region of those shapes is drawn as a picture, words and all, and its
    lines leave the flow. A single title on one bar stays a banner.
    """
    import fitz

    from core.docx_converter import ImageBlock
    from core.table_rebuild import visible_drawings

    on_colour = [b for b in blocks if _kind(b) == "text" and getattr(b, "fill", "") and _light(getattr(b, "color", "") or "FFFFFF")]
    if len(on_colour) < 3:
        return blocks
    shapes = []
    for drawing in visible_drawings(page):
        rect = drawing.get("rect")
        fill = drawing.get("fill")
        if rect is None or not fill or all(c >= 0.94 for c in fill[:3]):
            continue
        if rect.width * rect.height < 800 or rect.width > page.rect.width * 0.9:
            continue
        shapes.append(fitz.Rect(rect))
    figures: list = []
    for block in on_colour:
        box = fitz.Rect(_box(block))
        hosts = [shape for shape in shapes if shape.intersects(box)]
        if not hosts:
            continue
        area = fitz.Rect(hosts[0])
        for shape in hosts[1:]:
            area |= shape
        figures.append(area)
    # Shapes side by side on one row (the steps of an infographic) are one
    # figure: areas that share most of their height are joined.
    merged = True
    while merged:
        merged = False
        for i in range(len(figures)):
            for j in range(i + 1, len(figures)):
                a, b = figures[i], figures[j]
                shared = min(a.y1, b.y1) - max(a.y0, b.y0)
                if a.intersects(b) or shared >= min(a.height, b.height) * 0.5:
                    figures[i] = a | b
                    del figures[j]
                    merged = True
                    break
            if merged:
                break
    kept = list(blocks)
    for figure in figures:
        inside = [b for b in kept if _kind(b) == "text" and figure.contains(fitz.Point((_box(b)[0] + _box(b)[2]) / 2, (_box(b)[1] + _box(b)[3]) / 2))]
        if len(inside) < 3 or figure.height < 40:
            continue  # a banner, not a figure
        parts = [shape for shape in shapes if shape.intersects(figure)]
        starts = [_box(b)[0] for b in inside]
        if len(parts) <= 1 and max(starts) - min(starts) <= 4.0:
            continue  # one bar of lines under each other: a heading box
        # Shapes that touch each other on one row belong to one figure.
        for shape in shapes:
            if shape.intersects(figure + (-6, -6, 6, 6)):
                figure |= shape
        try:
            data = page.get_pixmap(matrix=fitz.Matrix(2.5, 2.5), clip=figure & page.rect, alpha=False).tobytes("png")
        except Exception:
            continue
        kept = [b for b in kept if b not in inside]
        kept.append(ImageBlock((figure.x0, figure.y0, figure.x1, figure.y1), data, figure.width, figure.height, "center"))
    return kept


def _line_pitch(blocks: list) -> None:
    """
    The distance between baselines the PDF used, as a share of the type size.

    Consecutive lines of one column give it; the page's middle value is kept
    on every text block so a paragraph is set with the same line spacing as
    the PDF instead of the output font's own (often much taller) spacing.
    """
    texts = sorted((b for b in blocks if _kind(b) == "text"), key=lambda b: _box(b)[1])
    ratios = []
    for a, b in zip(texts, texts[1:]):
        ax0, ay0, ax1, ay1 = _box(a)
        bx0, by0, bx1, by1 = _box(b)
        if min(ax1, bx1) - max(ax0, bx0) < min(ax1 - ax0, bx1 - bx0) * 0.3:
            continue
        size = float(a.size or 11)
        step = by0 - ay0
        if 0.9 * size <= step <= 2.2 * size and abs(float(b.size or 11) - size) < 1.0:
            ratios.append(step / size)
    if len(ratios) < 3:
        return
    ratio = sorted(ratios)[len(ratios) // 2]
    for block in texts:
        block.pitch_ratio = ratio


_WIDTHS: dict[str, object] = {}


def _advances(family: str):
    """Character -> advance (in ems) for an installed family, or None."""
    if family in _WIDTHS:
        return _WIDTHS[family]
    _WIDTHS[family] = None
    try:
        from fontTools.ttLib import TTFont

        from core.font_repair import _family_files, _key_name

        files = _family_files().get(_key_name(family)) or []
        if not files:
            return None
        path, index = files[0]
        font = TTFont(path, fontNumber=index, lazy=True)
        cmap = font.getBestCmap() or {}
        metrics = font["hmtx"].metrics
        units = float(font["head"].unitsPerEm or 1000)
        _WIDTHS[family] = {chr(code): metrics[name][0] / units for code, name in cmap.items() if name in metrics}
    except Exception:
        _WIDTHS[family] = None
    return _WIDTHS[family]


def _width_factor(text: str, source_family: str) -> float:
    """
    How much smaller the output font must be set to take the PDF font's room.

    The same text is measured, letter by letter, in the PDF's own family and
    in the family the file is written in. A narrow font such as Sakkal
    Majalla replaced by a wider one would otherwise push every page onto
    two. Never below 70%, never larger than the PDF.
    """
    from core.docx_converter import _FONT, auto_fonts, written_family

    target = (_FONT.get() or "").strip()
    if not target and auto_fonts():
        target = written_family(source_family or "", text)
    if not target or not source_family or _key(target) == _key(source_family) or len(text) < 4:
        return 1.0
    out = _advances(target)
    src = _advances(source_family)
    if not out or not src:
        return 1.0
    default_out = out.get("\u0628", 0.5)
    default_src = src.get("\u0628", 0.5)
    wide = sum(out.get(char, default_out) for char in text)
    narrow = sum(src.get(char, default_src) for char in text)
    if wide <= 0 or narrow <= 0 or wide <= narrow * 1.02:
        return 1.0
    return max(0.7, narrow / wide)


def _key(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (name or "").lower())


def _fit_to_output_font(blocks: list) -> None:
    """
    Shrink type that the output font draws wider than the PDF's font did.

    Written in one fixed family, a line set in a narrow font (Sakkal
    Majalla) takes far more room in a wide one (Times New Roman) at the same
    point size, and a page runs onto two or three. Each line is measured in
    the output family; when it would be wider than it was printed, its size
    shrinks by that ratio (never below 70%). A block keeps the ratio of its
    widest lines, so a paragraph shrinks as one.
    """
    from core.docx_converter import _FONT

    family = (_FONT.get() or "").strip()
    if not family:
        return
    advances = _advances(family)
    if not advances:
        return
    for block in blocks:
        if _kind(block) != "text":
            continue
        text = block.text or ""
        printed = _box(block)[2] - _box(block)[0]
        size = float(block.size or 11)
        if printed <= 0 or len(text) < 8:
            continue
        natural = sum(advances.get(char, advances.get("\u0628", 0.5)) for char in text) * size
        if natural <= printed * 1.02:
            continue
        block.size = size * max(0.7, printed / natural)


def _set_alignment(blocks: list, page_width: float) -> None:
    """Centre a line that sits in the middle of its column, away from both edges."""
    gutter = find_gutter(blocks, page_width)
    texts = [b for b in blocks if _kind(b) == "text"]
    for block in texts:
        x0, _y0, x1, _y1 = _box(block)
        if gutter is not None and x1 <= gutter + 1:
            side = [b for b in texts if _box(b)[2] <= gutter + 1]
        elif gutter is not None and x0 >= gutter - 1:
            side = [b for b in texts if _box(b)[0] >= gutter - 1]
        else:
            side = texts
        left = min(_box(b)[0] for b in side)
        right = max(_box(b)[2] for b in side)
        width = max(1.0, right - left)
        if (x1 - x0) > width * 0.8:
            continue
        middle = (x0 + x1) / 2.0
        if abs(middle - (left + right) / 2.0) <= width * 0.06 and x0 - left > width * 0.08 and right - x1 > width * 0.08:
            block.align = "center"
        elif _latin(block.text or "") and x0 - left > width * 0.3 and (x1 - x0) < width * 0.6:
            # An English line set well in from the margin (a signature's
            # name and title under it) keeps its indent.
            block.indent = x0 - left


def _light(colour: str) -> bool:
    value = colour.lstrip("#")
    try:
        red, green, blue = int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
    except (ValueError, IndexError):
        return False
    return 0.299 * red + 0.587 * green + 0.114 * blue > 200


def _colour_under(page, box) -> str:
    """The commonest colour of the page around a line (its background)."""
    import fitz

    try:
        rect = fitz.Rect(box) + (-2, -2, 2, 2)
        pixmap = page.get_pixmap(matrix=fitz.Matrix(0.5, 0.5), clip=rect & page.rect, alpha=False)
    except Exception:
        return ""
    counts: dict[tuple, int] = {}
    samples = pixmap.samples
    n = pixmap.n
    for i in range(0, len(samples) - n + 1, n):
        key = tuple(samples[i + c] // 16 * 16 for c in range(3))
        counts[key] = counts.get(key, 0) + 1
    if not counts:
        return ""
    red, green, blue = max(counts, key=counts.get)
    return "%02X%02X%02X" % (red, green, blue)


def _sizes_in(page, box) -> list[float]:
    """Type sizes of the text drawn inside a box."""
    sizes = []
    try:
        for trace in page.get_texttrace() or []:
            for raw in trace.get("chars") or []:
                x0, y0, x1, y1 = raw[3]
                if box[0] <= (x0 + x1) / 2 <= box[2] and box[1] <= (y0 + y1) / 2 <= box[3] and chr(raw[0]).strip():
                    sizes.append(float(trace.get("size") or 0))
    except Exception:
        return []
    return [size for size in sizes if size > 0]


def _decoration(page, rect) -> bool:
    try:
        from core.table_rebuild import is_decoration

        return is_decoration(page, tuple(rect))
    except Exception:
        return False


def _other_glyphs(page) -> int:
    """Glyphs painted at an angle or as outlines (the flow writes none of them)."""
    from core.docx_converter import _upright

    count = 0
    try:
        traces = page.get_texttrace() or []
    except Exception:
        return 0
    filled = _filled_spots(traces)
    for trace in traces:
        kind = int(trace.get("type") or 0)
        if kind == 3:
            continue
        if kind == 1 and _outline_copy(trace, filled):
            continue  # an outline drawn over the same filled text
        if kind != 0 or not _upright(trace):
            count += sum(1 for raw in trace.get("chars") or [] if chr(int(raw[0])).strip())
    return count


def _filled_spots(traces) -> set:
    spots = set()
    for trace in traces:
        if int(trace.get("type") or 0) == 0:
            for raw in trace.get("chars") or []:
                spots.add((raw[0], round(raw[2][0]), round(raw[2][1])))
    return spots


def _outline_copy(trace, filled: set) -> bool:
    """True when a stroked trace repeats filled glyphs at the same spots."""
    chars = [raw for raw in trace.get("chars") or [] if chr(int(raw[0])).strip()]
    if not chars:
        return True
    same = sum(1 for raw in chars if (raw[0], round(raw[2][0]), round(raw[2][1])) in filled)
    return same >= len(chars) * 0.8


def page_flows_well(page, payload) -> tuple[bool, str]:
    """
    Whether a faithful reading can be written as flowing text without loss.

    Flowing text has no page picture under it. A page whose glyphs could not
    all be read as text (a broken font map), whose text is drawn at an angle
    or as outlines, or that is mostly pictures and drawings, would lose what
    only the picture carried, or turn into a long run of loose pictures.
    Such a page keeps the positioned layout instead.
    """
    import fitz

    from core.faithful import _visible_glyphs

    glyphs = max(1, _visible_glyphs(page))
    kept = int(getattr(payload, "kept_in_picture", 0) or 0)
    if kept > max(3, glyphs * 0.02):
        return False, f"{kept} of {glyphs} glyphs could only be kept in the page picture"
    tokens = [t for line in payload.lines for t in (line.text or "").split() if re.search(r"[\u0600-\u06FF]", t)]
    mixed = sum(1 for t in tokens if re.search(r"[A-Za-z|•¢´¦…]", t))
    if len(tokens) >= 12 and mixed >= 5 and mixed / len(tokens) >= 0.04:
        return False, f"{mixed} of {len(tokens)} Arabic words carry Latin letters or symbols (broken font map)"
    if any("drawn as an outline" in note or "set at an angle" in note for note in payload.notes):
        # A few such glyphs (a word in a logo, a rotated page tab) are not
        # worth the page; many are.
        odd = _other_glyphs(page)
        if odd > max(20, glyphs * 0.05):
            return False, f"{odd} glyphs set at an angle or drawn as outlines"
    if any(note.startswith("Chart/figure") and "overlapping text labels" in note for note in payload.notes):
        return False, "a figure carries text labels"
    area = float(page.rect.width * page.rect.height) or 1.0
    # A table that could not be rebuilt is written as its picture. When that
    # picture is a large share of the page, its words would be lost in flow.
    for table in getattr(payload, "tables", None) or []:
        if getattr(table, "usable", True) and getattr(table, "rows", None):
            continue
        box = fitz.Rect(table.bbox) & page.rect
        if not box.is_empty and box.get_area() / area > 0.2:
            return False, f"a table that could not be rebuilt covers {box.get_area() / area:.0%} of the page"
    pictures = 0
    covered = 0.0
    try:
        infos = page.get_image_info() or []
    except Exception:
        infos = []
    rebuilt = [fitz.Rect(t.bbox) for t in (getattr(payload, "tables", None) or [])
               if getattr(t, "usable", True) and getattr(t, "rows", None)]
    for info in infos:
        rect = fitz.Rect(info.get("bbox") or (0, 0, 0, 0)) & page.rect
        if rect.is_empty or rect.width < 12 or rect.height < 12 or rect.get_area() / area > 0.85:
            continue
        if any((box & rect).get_area() >= rect.get_area() * 0.6 for box in rebuilt):
            continue  # this picture was a table and is written as one
        if _decoration(page, tuple(float(v) for v in (info.get("bbox") or rect))):
            continue  # a backdrop, not written in the flow
        if int(info.get("width") or 99) <= 4 or int(info.get("height") or 99) <= 4:
            continue
        pictures += 1
        covered += rect.get_area()
    if pictures > 6 or covered / area > 0.45:
        return False, f"{pictures} pictures cover {covered / area:.0%} of the page"
    return True, ""
