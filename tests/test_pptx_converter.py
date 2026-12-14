# -*- coding: utf-8 -*-
"""PDF to PowerPoint: slides, editable text, Arabic direction, tables and pictures."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import fitz
import pytest

from core import faithful
from core.pptx_converter import PptxError, _group_lines, _leader_last, convert_pdf_to_pptx, parse_pages

_ARABIC_FONT = next(
    (path for path in (
        "/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ) if Path(path).is_file()),
    None,
)


def _slides_xml(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as package:
        names = sorted(
            (name for name in package.namelist() if name.startswith("ppt/slides/slide") and name.endswith(".xml")),
            key=lambda name: int(name[len("ppt/slides/slide"):-4]),
        )
        return [package.read(name).decode("utf-8") for name in names]


def _sample_pdf(path: Path) -> None:
    document = fitz.open()
    page = document.new_page(width=720, height=405)
    page.draw_rect(fitz.Rect(0, 0, 720, 60), color=None, fill=(0.1, 0.2, 0.4))
    page.insert_text((40, 40), "Quarterly Review", fontsize=24, fontname="hebo", color=(1, 1, 1))
    y = 100
    for text in (
        "Revenue grew in every region during the quarter,",
        "with the strongest growth in the northern markets",
        "and steady demand from returning customers.",
    ):
        page.insert_text((40, y), text, fontsize=12, fontname="helv")
        y += 16
    # A ruled table, two columns and three rows.
    left, top, widths, height = 40, 200, (160, 120), 24
    for row in range(4):
        page.draw_line((left, top + row * height), (left + sum(widths), top + row * height), color=(0, 0, 0), width=0.8)
    for x in (left, left + widths[0], left + sum(widths)):
        page.draw_line((x, top), (x, top + 3 * height), color=(0, 0, 0), width=0.8)
    cells = (("Region", "Sales"), ("North", "1,200"), ("South", "950"))
    for row, (name, value) in enumerate(cells):
        page.insert_text((left + 6, top + row * height + 16), name, fontsize=11, fontname="helv")
        page.insert_text((left + widths[0] + 6, top + row * height + 16), value, fontsize=11, fontname="helv")
    # A photo-like picture.
    picture = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 60, 40), False)
    picture.set_rect(picture.irect, (200, 120, 40))
    page.insert_image(fitz.Rect(480, 200, 660, 320), stream=picture.tobytes("png"))
    if _ARABIC_FONT:
        second = document.new_page(width=720, height=405)
        second.insert_font(fontname="ar", fontfile=_ARABIC_FONT)
        writer = fitz.TextWriter(second.rect)
        font = fitz.Font(fontfile=_ARABIC_FONT)
        writer.append((380, 100), "تقرير الربع الأول للشركة", font=font, fontsize=20, right_to_left=True)
        writer.append((380, 140), "نمو المبيعات في جميع المناطق", font=font, fontsize=14, right_to_left=True)
        writer.write_text(second)
    document.save(str(path))
    document.close()


def test_slides_keep_text_tables_and_pictures(tmp_path):
    source = tmp_path / "deck.pdf"
    target = tmp_path / "deck.pptx"
    _sample_pdf(source)
    result = convert_pdf_to_pptx(source, target)
    pages = fitz.open(str(source)).page_count
    assert result.slides == pages
    from pptx import Presentation

    deck = Presentation(str(target))
    assert len(deck.slides) == pages
    assert deck.slide_width == 720 * 12700 and deck.slide_height == 405 * 12700
    first = deck.slides[0]
    texts = " ".join(shape.text_frame.text for shape in first.shapes if shape.has_text_frame)
    assert "Quarterly Review" in texts
    assert "Revenue grew in every region" in texts
    # The three paragraph lines share one text box, one paragraph per line.
    box = next(shape for shape in first.shapes if shape.has_text_frame and "Revenue" in shape.text_frame.text)
    assert len(box.text_frame.paragraphs) == 3
    tables = [shape for shape in first.shapes if shape.has_table]
    assert tables, "the ruled table should be a native table"
    cells = [cell.text for row in tables[0].table.rows for cell in row.cells]
    assert "North" in cells and "1,200" in cells
    pictures = [shape for shape in first.shapes if shape.shape_type == 13]
    # The page background and the lifted photo.
    assert len(pictures) >= 2
    xml = _slides_xml(target)[0]
    assert 'b="1"' in xml  # the bold title
    assert "FFFFFF" in xml  # its white colour


@pytest.mark.skipif(_ARABIC_FONT is None, reason="no Arabic font to draw the sample")
def test_arabic_slide_reads_right_to_left(tmp_path):
    source = tmp_path / "deck.pdf"
    target = tmp_path / "deck.pptx"
    _sample_pdf(source)
    convert_pdf_to_pptx(source, target, pages="2")
    xml = _slides_xml(target)[0]
    assert 'rtl="1"' in xml and 'algn="r"' in xml
    assert 'lang="ar-SA"' in xml
    assert "تقرير الربع الأول" in xml


def test_picture_mode_gives_one_picture_per_slide(tmp_path):
    source = tmp_path / "deck.pdf"
    target = tmp_path / "deck.pptx"
    _sample_pdf(source)
    result = convert_pdf_to_pptx(source, target, mode="picture")
    assert result.picture_slides == result.slides
    assert result.text_boxes == 0
    assert all("<a:t>" not in xml for xml in _slides_xml(target))


def test_page_ranges():
    assert parse_pages("", 5) == [0, 1, 2, 3, 4]
    assert parse_pages("2-3,5", 5) == [1, 2, 4]
    assert parse_pages("٢-٣", 5) == [1, 2]
    with pytest.raises(PptxError):
        parse_pages("9", 5)


def _chunk(text, width=10.0, rtl=True):
    return faithful.Chunk(text, "Arial", 0, 12, False, False, "000000", rtl, not text.strip(), width)


def test_contents_number_follows_its_leader():
    chunks = [_chunk("تعريفات"), _chunk(" "), _chunk("3", rtl=False), _chunk(" "), _chunk("." * 40, 300)]
    line = faithful.Line(50, 100, 540, 114, 112, 12, True, "", chunks)
    _leader_last(line)
    assert [chunk.text for chunk in line.chunks] == ["تعريفات", " ", "." * 40, " ", "3"]


def test_lines_group_into_blocks():
    def line(y, x0, x1, size=12):
        return faithful.Line(x0, y - size, x1, y + 3, y, size, False, "word word", [_chunk("word", rtl=False)])

    paragraph = [line(100, 40, 400), line(116, 40, 380), line(132, 40, 300)]
    other = [line(200, 40, 200, 20)]
    groups = _group_lines(paragraph + other)
    assert sorted(len(group.lines) for group in groups) == [1, 3]


def test_wrong_password_is_reported(tmp_path):
    source = tmp_path / "locked.pdf"
    document = fitz.open()
    document.new_page().insert_text((72, 72), "secret text here for the test", fontsize=12)
    document.save(str(source), encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="right", owner_pw="right")
    document.close()
    with pytest.raises(PptxError):
        convert_pdf_to_pptx(source, tmp_path / "out.pptx", password="wrong")
    result = convert_pdf_to_pptx(source, tmp_path / "out.pptx", password="right")
    assert result.slides == 1


def test_cells_take_the_page_text_with_breakable_spaces():
    from core.pptx_converter import _cells_from_page
    from core.table_rebuild import RebuiltTable

    document = fitz.open()
    page = document.new_page(width=400, height=300)
    page.insert_text((14, 30), "Confirm\xa0the\xa0name\xa0and\xa0anti-", fontsize=10, fontname="helv")
    page.insert_text((14, 43), "fraud\xa0policies", fontsize=10, fontname="helv")
    page.insert_text((214, 30), "Bold label", fontsize=10, fontname="hebo")
    table = RebuiltTable(kind="vector", bbox=(10, 15, 390, 60), rows=[["", ""]], widths=[200, 180], heights=[45])
    _cells_from_page(page, table)
    text = "".join(run[0] for run in table.styles[(0, 0)])
    assert "\xa0" not in text and "anti-fraud policies" in text
    assert table.styles[(0, 1)][0][1] is True  # bold from the page's font
    assert 12 <= table._pptx_pitch <= 14
