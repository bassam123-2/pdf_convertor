"""
A letter or form printed as one picture, rebuilt as editable text: the
pieces that make the rebuilt page read back right, and the table writer
that keeps a cell's pictures.
"""

from __future__ import annotations

import io
import re
import zipfile

import fitz
import numpy as np
import pytest

from core import scan_rebuild
from core.table_rebuild import RebuiltTable, cell_pictures


def _png(width: int, height: int, colour=(20, 90, 80)) -> bytes:
    pixmap = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, width, height), False)
    pixmap.set_rect(pixmap.irect, colour)
    return pixmap.tobytes("png")


def test_visual_order_keeps_numbers_and_latin_running_left_to_right():
    assert scan_rebuild._visual("رقم ١٢٣") == "١٢٣ مقر"
    assert scan_rebuild._visual("abc") == "abc"
    assert scan_rebuild._visual("موقع www.mc.gov.sa") == "www.mc.gov.sa عقوم"


@pytest.mark.skipif(scan_rebuild._arabic_face() is None, reason="no Arabic face in this MuPDF")
def test_rebuilt_arabic_reads_back_as_its_letters():
    document = fitz.open()
    page = document.new_page(width=300, height=100)
    word = scan_rebuild._Word("وزارة التجارة", 60, 30, 240, 50, 99.0, size=14.0, baseline=46.0)
    scan_rebuild._write_arabic(page, word, set())
    text = page.get_text().strip()
    # Base letters (no presentation forms), the words kept apart.
    assert not re.search(r"[\uFB50-\uFDFF\uFE70-\uFEFF]", text)
    assert text == "وزارة التجارة"


def test_an_emblem_on_a_coloured_square_is_kept():
    zoom = scan_rebuild._ZOOM
    side = int(60 * zoom)
    image = np.full((side, side, 3), 255, np.uint8)
    image[:, :] = (5, 88, 80)
    inner = slice(int(10 * zoom), int(50 * zoom))
    image[inner, inner] = (255, 255, 255)
    away = np.zeros((side, side), np.uint8)
    away[inner, inner] = 255
    box = (int(10 * zoom), int(10 * zoom), int(40 * zoom), int(40 * zoom))
    fill = (0.0, 0.0, 60.0, 60.0, (5, 88, 80))
    assert not scan_rebuild._fill_shading(box, [fill], image, away)
    # Its own shading, a shade off the fill colour, is no mark.
    image[inner, inner] = (25, 108, 100)
    assert scan_rebuild._fill_shading(box, [fill], image, away)


def test_a_value_kept_as_a_picture_stays_in_its_cell_under_its_label():
    document = fitz.open()
    page = document.new_page(width=300, height=200)
    page.insert_text((40, 40), "Number", fontsize=10)
    page.insert_image(fitz.Rect(30, 50, 90, 59), stream=_png(120, 18))
    columns, rows_y = [20.0, 120.0, 280.0], [20.0, 80.0, 140.0]
    cells = [[(0, 0), (1, 1)], [(0, 0), (1, 1)]]
    class Atom:
        def __init__(self, x0, y0, x1, y1):
            self.x0, self.y0, self.x1, self.y1 = x0, y0, x1, y1

    below: set = set()
    found = cell_pictures(page, columns, rows_y, cells, [Atom(40, 31, 80, 41)], below)
    assert [(row, column) for row, column, *_ in found] == [(0, 0)]
    assert below == {(0, 0)}


def test_faithful_table_keeps_the_pictures_in_its_cells():
    from docx import Document

    from core.faithful import _write_floating_table

    table = RebuiltTable(
        kind="vector",
        bbox=(40.0, 100.0, 400.0, 220.0),
        rows=[["Number", "Ministry"], ["", "Chamber"]],
        widths=[120.0, 240.0],
        heights=[60.0, 60.0],
        images=[(0, 0, _png(60, 20), 60.0, 20.0), (1, 1, _png(40, 40), 40.0, 40.0)],
    )
    table.images_below = {(0, 0)}
    document = Document()
    counts: dict = {}
    _write_floating_table(document, table, 1.0, 0.0, 0.0, counts)
    buffer = io.BytesIO()
    document.save(buffer)
    xml = zipfile.ZipFile(buffer).read("word/document.xml").decode("utf-8")
    grid = xml[xml.index("<w:tbl>"): xml.index("</w:tbl>")]
    assert "<w:tblpPr" in grid
    assert grid.count("<w:drawing>") == 2
    first_cell = grid[: grid.index("</w:tc>")]
    # The label first, its value under it.
    assert first_cell.index("Number") < first_cell.index("<w:drawing>")
    assert counts.get("tables") == 1
