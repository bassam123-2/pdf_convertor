"""Scans stored in layers, margin marks and per-document caches."""
from __future__ import annotations

import io
import re
import zipfile

import fitz

from core import scan_rebuild
from core.doc_key import document_key


def _png(width: int, height: int, colour=(20, 40, 200)) -> bytes:
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, width, height), False)
    pix.set_rect(pix.irect, colour)
    return pix.tobytes("png")


def test_closed_documents_do_not_share_a_key():
    keys = set()
    for _ in range(5):
        document = fitz.open()
        document.new_page()
        keys.add(document_key(document))
        assert document_key(document) == document_key(document)
        document.close()
    assert len(keys) == 5


def test_a_layered_scan_is_flattened_into_one_picture():
    document = fitz.open()
    page = document.new_page(width=595, height=842)
    page.insert_image(page.rect, stream=_png(300, 420, (250, 250, 250)))
    page.insert_image(fitz.Rect(40, 40, 400, 80), stream=_png(100, 12, (10, 10, 10)))
    page.insert_image(fitz.Rect(40, 100, 500, 300), stream=_png(100, 40, (10, 10, 10)))
    assert scan_rebuild._layered(page)
    flat = scan_rebuild.flattened(page)
    assert flat is not None
    assert len(flat[1].get_image_info()) == 1
    assert abs(flat[1].rect.width - 595) < 1


def test_a_plain_scan_is_not_flattened():
    document = fitz.open()
    page = document.new_page(width=595, height=842)
    page.insert_image(page.rect, stream=_png(300, 420, (250, 250, 250)))
    assert not scan_rebuild._layered(page)
    assert scan_rebuild.flattened(page) is None


def test_margin_initials_float_beside_the_text():
    from docx import Document

    from core.docx_converter import ImageBlock, TextBlock
    from core.flow_layout import write_flow_page

    blocks = []
    for index in range(6):
        y = 100 + index * 16
        blocks.append(TextBlock(kind="paragraph", align="left", text=f"Line {index} of the running text on this page goes on.", bbox=(36, y, 520, y + 11), size=10))
    blocks.append(ImageBlock(data=_png(40, 120), bbox=(545, 110, 576, 200), width=31, height=90))
    word = Document()
    write_flow_page(word, blocks, 595, 842, {})
    out = io.BytesIO()
    word.save(out)
    xml = zipfile.ZipFile(out).read("word/document.xml").decode()
    assert "<wp:anchor" in xml and "<wp:inline" not in xml
    # The first paragraph holds the mark; the text keeps no indent for it.
    assert not re.search(r'<w:ind [^>]*w:left="[0-9]{4,}"', xml)


def test_a_title_bar_over_a_label_table_is_one_merged_cell():
    from core.table_rebuild import RebuiltTable, _merged_cells, table_is_usable

    document = fitz.open()
    page = document.new_page(width=595, height=842)
    page.draw_rect(fitz.Rect(40, 100, 540, 130), color=None, fill=(0.05, 0.1, 0.2))
    page.insert_text((46, 120), "LAYER 2 - REPORTS TO SHARED SERVICES COMMITTEE", fontname="helv", fontsize=9, color=(1, 1, 1))
    labels = ["ROLE COVERED", "MEMBERS", "CHAIR", "AUTHORITY"]
    for index, label in enumerate(labels):
        y = 130 + index * 30
        page.insert_text((46, y + 18), label, fontname="helv", fontsize=8)
        page.insert_text((140, y + 18), "A long value that runs across most of the cell beside its label, " * 2, fontname="helv", fontsize=7)
        page.draw_line((40, y + 30), (540, y + 30), color=(0.6, 0.6, 0.6), width=1)
    page.draw_line((133, 130), (133, 250), color=(0.6, 0.6, 0.6), width=1)
    rows = [["LAYER 2 - REPORTS", "TO SHARED SERVICES COMMITTEE"]] + [[label, "value " * 20] for label in labels]
    widths, heights = [93.0, 407.0], [30.0] * 5
    merged, spans = _merged_cells(page, (40, 100, 540, 250), rows, widths, heights)
    assert spans[0] == [(0, 1)] and spans[1] == [(0, 0), (1, 1)]
    assert "SHARED SERVICES" in merged[0][0] and merged[0][1] == ""
    table = RebuiltTable(kind="vector", bbox=(40, 100, 540, 250), rows=merged, fills=[], widths=widths,
                         heights=heights, confidences=[], rules=True, rtl=False, notes=[], spans=spans)
    assert table_is_usable(table)
