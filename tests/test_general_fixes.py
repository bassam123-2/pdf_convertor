# -*- coding: utf-8 -*-
"""Faults found by the quality checks stay fixed. None of them is tied to one file."""

from __future__ import annotations

import zipfile
from dataclasses import dataclass
from pathlib import Path

import fitz
import pytest

from core import flow_layout, ligature_repair
from core.docx_converter import TextBlock, WordOptions, convert_arabic_pdf_to_docx, read_word_build
from core.faithful import _dedupe_fake_bold, _overfull_arabic_text

ROOT = Path(__file__).resolve().parent.parent
FILES = ROOT / "tests" / "corpus" / "files"
RELATED = FILES / "related_party_bilingual.pdf"
BORDERED = FILES / "table_bordered.pdf"
FAKE_BOLD = FILES / "fake_bold_overprint.pdf"


@dataclass
class Glyph:
    text: str
    x0: float
    x1: float
    origin_y: float = 100.0
    size: float = 12.0
    y0: float = 90.0
    y1: float = 102.0
    origin_x: float = 0.0
    bold: bool = False
    flags: int = 0


# --- lam-alef ligatures with a wrong Unicode value -------------------------


def test_shifted_ligature_codes_map_back_exactly():
    assert [ligature_repair.truncated_ligature(chr(c)) for c in range(0x3F5, 0x3FD)] == [
        "لآ", "لآ", "لأ", "لأ", "لإ", "لإ", "لا", "لا",
    ]
    assert ligature_repair.truncated_ligature("a") is None


def test_foreign_letter_in_an_arabic_word_uses_the_documents_own_spelling():
    # "الأطراف" stored visually with a Canadian letter in place of لأ.
    letters = ["ف", "ا", "ر", "ط", "ᕓ", "ا"]
    glyphs = [Glyph(t, 100 - i * 6, 106 - i * 6) for i, t in enumerate(letters)]
    known = ligature_repair.vocabulary(["الأطراف ذوي العلاقة"])
    assert ligature_repair.repair_atoms(glyphs, known) == 1
    assert glyphs[4].text == "لأ"


def test_a_greek_letter_in_english_text_is_left_alone():
    glyphs = [Glyph(t, 10 + i * 6, 16 + i * 6) for i, t in enumerate("ϻab")]
    assert ligature_repair.repair_atoms(glyphs, None) == 0
    assert glyphs[0].text == "ϻ"


# --- doubled letters are not fake bold --------------------------------------


def test_double_letters_survive_fake_bold_removal():
    # "all": the two l glyphs are 2.7 pt apart, one glyph width.
    glyphs = [Glyph("a", 0, 5.3), Glyph("l", 5.3, 8.0), Glyph("l", 8.0, 10.7)]
    assert "".join(g.text for g in _dedupe_fake_bold(glyphs)) == "all"


def test_an_overprinted_copy_is_still_removed():
    glyphs = [Glyph("B", 0, 8), Glyph("B", 0.4, 8.4)]
    kept = _dedupe_fake_bold(glyphs)
    assert len(kept) == 1 and kept[0].bold


def test_ordinary_arabic_words_are_not_called_twins():
    assert not _overfull_arabic_text("التعاملات", 40, 12)
    assert not _overfull_arabic_text("تلاماعتلا", 40, 12)
    assert _overfull_arabic_text("تعامتتعاملات", 40, 12)


# --- flowing editable layout -------------------------------------------------


def _block(text, x0, y0, x1, y1):
    return TextBlock("paragraph", (x0, y0, x1, y1), text)


def test_two_side_by_side_columns_are_found():
    blocks = []
    for row in range(6):
        y = 100 + row * 20
        blocks.append(_block("English line", 40, y, 280, y + 12))
        blocks.append(_block("سطر عربي", 320, y, 560, y + 12))
    gutter = flow_layout.find_gutter(blocks, 600)
    assert gutter is not None and 280 <= gutter <= 320
    kinds = [kind for kind, _ in flow_layout._runs(blocks, gutter, 600)]
    assert kinds == ["columns"]


def test_one_column_page_has_no_gutter():
    blocks = [_block("line", 40, 100 + i * 20, 560, 112 + i * 20) for i in range(8)]
    assert flow_layout.find_gutter(blocks, 600) is None


def test_digits_stay_with_the_arabic_around_them():
    assert flow_layout._split_scripts("مقدمة .1") == ["مقدمة .1"]
    assert flow_layout._split_scripts("شركة Mezzan القابضة") == ["شركة ", "Mezzan", " القابضة"]


@pytest.mark.skipif(not RELATED.is_file(), reason="sample missing")
def test_editable_mode_writes_flowing_text_not_boxes(tmp_path):
    out = tmp_path / "related.docx"
    convert_arabic_pdf_to_docx(RELATED, out, options=WordOptions(mode="editable", page_spec="3"))
    with zipfile.ZipFile(out) as package:
        xml = package.read("word/document.xml").decode("utf-8")
    assert xml.count("<w:txbxContent") <= 2
    assert "Building a culture of professional conduct" in xml
    assert "التعاملات" in xml and "all employees" in xml


# --- pages and tables ----------------------------------------------------------


@pytest.mark.skipif(not RELATED.is_file(), reason="sample missing")
def test_cover_page_keeps_its_arabic_title():
    build = read_word_build(RELATED, options=WordOptions(mode="faithful", page_spec="1"))
    lines = [line.text for line in build.pages[0].faithful.lines]
    assert "سياسة التعاملات مع الأطراف ذوي" in lines
    assert "Related Parties Transactions" in lines


@pytest.mark.skipif(not FAKE_BOLD.is_file(), reason="sample missing")
def test_short_text_page_without_pictures_is_not_a_scan():
    build = read_word_build(FAKE_BOLD, options=WordOptions(mode="faithful"))
    assert build.pages[0].kind == "digital"
    assert build.pages[0].faithful is not None


@pytest.mark.skipif(not BORDERED.is_file(), reason="sample missing")
def test_floating_table_sits_on_its_drawn_grid(tmp_path):
    build = read_word_build(BORDERED, options=WordOptions(mode="faithful"))
    table = build.pages[0].faithful.tables[0]
    assert [round(v) for v in table.bbox] == [72, 110, 480, 290]
    assert [round(w) for w in table.widths] == [128, 140, 140]
    out = tmp_path / "bordered.docx"
    convert_arabic_pdf_to_docx(BORDERED, out, options=WordOptions(mode="faithful"))
    with zipfile.ZipFile(out) as package:
        xml = package.read("word/document.xml").decode("utf-8")
    assert "tblpXSpec" not in xml and "tblpYSpec" not in xml
    assert xml.index("<w:tblpPr") < xml.index("<w:tblW ")


def test_list_items_start_their_own_paragraph():
    from core.html_layout import merge_paragraphs

    lines = [
        _block("1. Interests regarding investment or", 40, 100, 280, 112),
        _block("ownership in a commercial activity", 40, 113, 270, 125),
        _block("2. A commercial activity or any facility", 40, 126, 280, 138),
    ]
    merged = merge_paragraphs(lines)
    assert [block.text[:2] for block in merged] == ["1.", "2."]


def test_side_by_side_columns_keep_printed_order(tmp_path):
    from docx import Document

    blocks = []
    for row in range(5):
        y = 100 + row * 20
        blocks.append(_block(f"English {row}", 40, y, 280, y + 12))
        blocks.append(_block(f"عربي {row}", 320, y, 560, y + 12))
    document = Document()
    flow_layout.write_flow_page(document, blocks, 600, 800, {})
    xml = document.element.xml
    assert '<w:bidiVisual w:val="0"/>' in xml
    assert xml.index("English 0") < xml.index("عربي 0")
    assert xml.count("<w:tblLayout") == 1


GUIDE = FILES / "competition_guide_ar.pdf"


@pytest.mark.skipif(not GUIDE.is_file(), reason="sample missing")
def test_broken_font_pages_stay_positioned_in_editable_mode():
    from core.font_repair import _candidates

    build = read_word_build(GUIDE, options=WordOptions(mode="editable", page_spec="2,9"))
    if _candidates("SakkalMajalla"):
        # The installed font reads the broken glyphs from their shapes: the
        # pages are sound text and may flow.
        texts = " ".join(getattr(b, "text", "") for page in build.pages for b in page.blocks)
        assert "المناهضة" in texts or any(page.frames for page in build.pages)
    else:
        # Both pages store Arabic letters as Latin ones: no flowing text for
        # them. They are read the way earlier versions read them (OCR text in
        # frames, or the faithful layout), not dropped into a page picture.
        assert all(page.frames for page in build.pages)


@pytest.mark.skipif(not RELATED.is_file(), reason="sample missing")
def test_clean_pages_still_flow():
    build = read_word_build(RELATED, options=WordOptions(mode="editable", page_spec="3"))
    assert build.pages[0].faithful is None and build.pages[0].blocks


def test_link_box_holds_no_visible_copy_of_the_address(tmp_path):
    links = FILES / "links_sample.pdf"
    if not links.is_file():
        pytest.skip("sample missing")
    out = tmp_path / "links.docx"
    convert_arabic_pdf_to_docx(links, out, options=WordOptions(mode="faithful"))
    with zipfile.ZipFile(out) as package:
        xml = package.read("word/document.xml").decode("utf-8")
    assert ">Page " not in xml


# --- invisible paint and coloured-cell tables -------------------------------


def _invisible_box_pdf(path):
    document = fitz.open()
    page = document.new_page(width=595, height=842)
    # A black rectangle at opacity 0 under a heading, as Word leaves under
    # linked contents entries.
    page.draw_rect(fitz.Rect(60, 90, 400, 112), color=None, fill=(0, 0, 0), fill_opacity=0)
    page.insert_text((70, 106), "Contents entry under an invisible box", fontsize=12)
    for row in range(6):
        page.insert_text((70, 160 + row * 20), f"Body line {row} with ordinary words in it", fontsize=11)
    document.save(path)


def test_invisible_paint_is_not_a_black_bar(tmp_path):
    from core.docx_converter import _drawing_paints
    from core.table_rebuild import visible_drawings

    pdf = tmp_path / "invisible.pdf"
    _invisible_box_pdf(pdf)
    page = fitz.open(pdf)[0]
    assert page.get_drawings()  # the PDF does hold the rectangle
    assert visible_drawings(page) == []
    assert _drawing_paints(page) == []
    out = tmp_path / "invisible.docx"
    for mode in ("editable", "faithful"):
        convert_arabic_pdf_to_docx(pdf, out, options=WordOptions(mode=mode))
        with zipfile.ZipFile(out) as package:
            xml = package.read("word/document.xml").decode("utf-8")
        assert 'val="000000"' not in xml.replace('w:color w:val="000000"', "")


def _colour_table_pdf(path):
    document = fitz.open()
    page = document.new_page(width=595, height=842)
    terms = ["Kingdom", "System", "Rules", "Guide", "Authority"]
    for row, term in enumerate(terms):
        top = 150 + row * 26
        page.draw_rect(fitz.Rect(440, top, 540, top + 26), color=None, fill=(0.16, 0.73, 0.69))
        page.insert_text((450, top + 17), term, fontsize=11, color=(1, 1, 1))
        page.insert_text((80, top + 17), f"The meaning of {term.lower()} in this guide", fontsize=11)
    document.save(path)


def test_coloured_cell_table_is_a_table_in_both_readers(tmp_path):
    import pdfplumber

    from core.docx_converter import TableBlock, extract_page

    pdf = tmp_path / "colour_table.pdf"
    _colour_table_pdf(pdf)
    page = fitz.open(pdf)[0]
    with pdfplumber.open(pdf) as plumber:
        blocks = extract_page(page, plumber.pages[0], set(), {}, "auto")
    tables = [b for b in blocks if isinstance(b, TableBlock)]
    assert len(tables) == 1 and len(tables[0].rows) == 5
    assert tables[0].rows[0][1] == "Kingdom"
    out = tmp_path / "colour_table.docx"
    convert_arabic_pdf_to_docx(pdf, out, options=WordOptions(mode="editable"))
    with zipfile.ZipFile(out) as package:
        xml = package.read("word/document.xml").decode("utf-8")
    assert "<w:tbl>" in xml and "Authority" in xml


EXTRACT = FILES / "guide_extract_7p.pdf"


@pytest.mark.skipif(not EXTRACT.is_file(), reason="sample missing")
def test_glyphs_drawn_as_shapes_are_not_colour_bars():
    from core.docx_converter import _drawing_paints

    document = fitz.open(EXTRACT)
    for page in document:
        assert "000000" not in {paint[4] for paint in _drawing_paints(page)}


def test_a_box_is_a_rectangle_not_a_letter():
    from core.table_rebuild import is_box

    rect = fitz.Rect(0, 0, 100, 20)
    assert is_box({"items": [("re", rect, 1)], "rect": rect})
    letter = [("l", fitz.Point(0, 0), fitz.Point(1, 1))] * 9 + [("c", 0, 0, 0, 0)] * 6
    assert not is_box({"items": letter, "rect": fitz.Rect(0, 0, 8, 10)})


SPLIT_GUIDE = FILES / "guide_split_7p.pdf"


@pytest.mark.skipif(not SPLIT_GUIDE.is_file(), reason="sample missing")
def test_label_cells_with_line_highlights_keep_their_rows():
    from core import table_rebuild

    page = fitz.open(SPLIT_GUIDE)[3]
    tables = table_rebuild.fill_tables(page)
    assert len(tables) == 1 and len(tables[0].rows) == 3


@pytest.mark.skipif(not SPLIT_GUIDE.is_file(), reason="sample missing")
def test_coloured_table_wins_over_a_line_grid_found_on_it(monkeypatch):
    # Newer PyMuPDF builds see the white gaps of a coloured table as a ruled
    # grid; that grid then failed to rebuild and the page lost its table.
    from core import table_rebuild

    class Grid:
        bbox = (52, 92, 546, 312)

    class Found:
        tables = [Grid()]

    page = fitz.open(SPLIT_GUIDE)[3]
    monkeypatch.setattr(fitz.Page, "find_tables", lambda self, *a, **k: Found())
    monkeypatch.setattr(table_rebuild, "_is_prose_column_frame", lambda page, table: False)
    kinds = [region.kind for region in table_rebuild.classify_regions(page) if "table" in region.kind]
    assert kinds == ["fill_table"]


# --- Word tables: thin border bars, shading boxes, pictures in cells ---------

LT13 = FILES / "lt13_programme_en.pdf"


def _word_style_table(path: Path) -> None:
    """A 3-column, 3-row table drawn the way Word exports it."""
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    xs = [50, 120, 260, 545]
    ys = [100, 120, 170, 220]
    grey = (0.8, 0.83, 0.88)
    for r in range(3):
        for c in range(3):
            cell = fitz.Rect(xs[c], ys[r], xs[c + 1], ys[r + 1])
            shade = (0.06, 0.09, 0.17) if r == 0 else ((0.89, 0.91, 0.94) if c == 0 else (1, 1, 1))
            page.draw_rect(cell, color=None, fill=shade)
            # Word shades each text line again inside the cell.
            page.draw_rect(fitz.Rect(cell.x0 + 4, cell.y0 + 4, cell.x1 - 4, cell.y0 + 15), color=None, fill=shade)
            ink = (1, 1, 1) if r == 0 else (0, 0, 0)
            page.insert_text((cell.x0 + 5, cell.y0 + 13), f"R{r}C{c} word", fontsize=8, color=ink)
    for y in ys:
        page.draw_rect(fitz.Rect(xs[0], y - 0.25, xs[-1], y + 0.25), color=None, fill=grey)
    for x in xs:
        page.draw_rect(fitz.Rect(x - 0.25, ys[0], x + 0.25, ys[-1]), color=None, fill=grey)
    doc.save(path)


def test_thin_border_bars_make_the_grid(tmp_path):
    from core.table_rebuild import rule_grids

    pdf = tmp_path / "word_table.pdf"
    _word_style_table(pdf)
    grids = rule_grids(fitz.open(pdf)[0])
    assert len(grids) == 1
    columns, rows_y, _cells = grids[0]
    assert len(columns) == 4 and len(rows_y) == 4


def test_word_table_keeps_three_columns_in_editable_mode(tmp_path):
    pdf = tmp_path / "word_table.pdf"
    _word_style_table(pdf)
    build = read_word_build(pdf, options=WordOptions(mode="editable", fit_a4=True, direction="auto"))
    tables = [b for page in build.pages for b in page.blocks if type(b).__name__ == "TableBlock"]
    assert len(tables) == 1
    assert [len(row) for row in tables[0].rows] == [3, 3, 3]
    assert tables[0].rows[1][2] == "R1C2 word"


def test_find_tables_never_runs_the_layout_step():
    from core import safe_tables

    seen = {}

    class Page:
        def find_tables(self, **kwargs):
            seen.update(kwargs)
            return []

    safe_tables.find_tables(Page(), vertical_strategy="lines")
    if safe_tables._HAS_LAYOUT:
        assert seen.get("use_layout") is False
    assert seen.get("vertical_strategy") == "lines"


def test_digits_inside_a_footer_line_stay(tmp_path):
    from core.docx_converter import _read_footer

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((60, 820), "Venue x 30 November 2026 x Asia 2026", fontsize=8)
    page.insert_text((530, 820), "7", fontsize=8)
    title, _label, number, _gap = _read_footer(page)
    assert "30 November 2026" in title and title.endswith("2026")
    assert number == 7


def test_raised_mark_does_not_split_its_line():
    from core.docx_converter import _cluster_baselines
    from core.arabic_fixer import _Atom

    def atom(text, x, oy):
        return _Atom(text, x, oy - 10, x + 5, oy + 3, x, oy, 0, 15.0, False)

    line = [atom("ب", 10, 429.8), atom("ت", 20, 429.4), atom("ّ", 30, 425.3), atom("ث", 40, 429.8)]
    assert len(_cluster_baselines(line)) == 1


@pytest.mark.skipif(not LT13.exists(), reason="sample missing")
def test_word_programme_tables_and_photos():
    build = read_word_build(LT13, options=WordOptions(mode="editable", fit_a4=True, direction="auto", page_spec="2-3"))
    agenda, speakers = [[b for b in page.blocks if type(b).__name__ == "TableBlock"] for page in build.pages]
    assert len(agenda) == 1 and len(agenda[0].rows) == 9 and all(len(row) == 3 for row in agenda[0].rows)
    assert agenda[0].rows[0] == ["Time", "Session & Venue", "Session Description & Objectives"]
    assert len(speakers) == 1 and len(speakers[0].images) == 3


def test_cards_side_by_side_become_one_table_row(tmp_path):
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 60, 70), False)
    pix.clear_with(230)
    png = pix.tobytes("png")
    for k, x in enumerate((40, 220, 400)):
        page.insert_image(fitz.Rect(x, 200, x + 160, 400), stream=png)
        for line in range(3):
            page.insert_text((x + 20, 320 + line * 14), f"card{k} line{line} text", fontsize=9)
    pdf = tmp_path / "cards.pdf"
    doc.save(pdf)
    build = read_word_build(pdf, options=WordOptions(mode="editable", fit_a4=True, direction="auto"))
    tables = [b for page in build.pages for b in page.blocks if type(b).__name__ == "TableBlock"]
    assert len(tables) == 1 and len(tables[0].rows) == 1 and len(tables[0].rows[0]) == 3
    assert tables[0].rows[0][0].startswith("card0 line0")


# --- words a broken font map left half Latin; symbol-font bullets; page check ---


def test_arabic_word_with_a_latin_letter_from_its_own_font_is_suspect():
    from core.arabic_fixer import _Atom
    from core.faithful import _mixed_token_ids

    def atom(text, x, font="Majalla"):
        return _Atom(text, x, 90, x + 5, 102, x, 100, 1, 12.0, False, "", font)

    garbled = [atom("n", 10), atom("ي", 15)]
    bullet = [atom("ü", 40, "Wingdings"), atom("ت", 45), atom("م", 50)]
    english = [atom("A", 80), atom("I", 85)]
    found = _mixed_token_ids(garbled + bullet + english)
    assert {id(a) for a in garbled} <= found
    assert not ({id(a) for a in bullet} & found)
    assert not ({id(a) for a in english} & found)


def test_symbol_font_letters_become_their_signs():
    from core.docx_converter import _symbol_char

    assert _symbol_char("ü", "Wingdings-Regular") == "✓"
    assert _symbol_char("§", "Wingdings") == "▪"
    assert _symbol_char("", "SymbolMT") == "•"
    assert _symbol_char("ü", "Calibri") == "ü"


def test_page_check_reports_kept_and_doubled_words(tmp_path):
    from core.page_check import score

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((60, 200), "alpha bravo charlie delta echo foxtrot golf hotel india juliet", fontsize=11)
    page.insert_text((60, 220), "kilo lima mike november oscar papa quebec romeo sierra tango", fontsize=11)
    page.insert_text((60, 240), "uniform victor whiskey xray yankee zulu one two three four", fontsize=11)
    good = type("R", (), {"blocks": [TextBlock("paragraph", (0, 0, 1, 1), page.get_text())], "faithful": None})()
    half = type("R", (), {"blocks": [TextBlock("paragraph", (0, 0, 1, 1), page.get_text()[:60])], "faithful": None})()
    twice = type("R", (), {"blocks": [TextBlock("paragraph", (0, 0, 1, 1), page.get_text() * 2)], "faithful": None})()
    assert score(page, good, 1).recall == 1.0 and not score(page, good, 1).weak
    assert score(page, half, 1).weak
    assert score(page, twice, 1).weak


# --- pages with no text layer ("Print to PDF", scans) -------------------------


def test_picture_beside_text_becomes_one_row(tmp_path):
    from core.docx_converter import ImageBlock
    from core.flow_layout import _media_rows

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 40, 30), False)
    pix.clear_with(120)
    picture = ImageBlock((40, 100, 170, 190), pix.tobytes("png"), 130, 90)
    lines = [
        TextBlock("heading", (200, 100, 550, 115), "A headline about the item", 12, True),
        TextBlock("paragraph", (200, 120, 550, 132), "The first line of the text that sits beside it", 10),
        TextBlock("paragraph", (200, 134, 550, 146), "and the second line of the same paragraph here", 10),
    ]
    out = _media_rows(page, [picture, *lines])
    assert len(out) == 1 and type(out[0]).__name__ == "TableBlock"
    assert out[0].images and out[0].images[0][1] == 0
    assert "headline" in out[0].rows[0][1] and "second line" in out[0].rows[0][1]


def test_pictures_repeated_on_every_page_leave_the_flow(tmp_path):
    from core.docx_converter import ImageBlock, _without_running_pictures

    doc = fitz.open()
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 50, 10), False)
    pix.clear_with(200)
    for _ in range(4):
        sheet = doc.new_page(width=595, height=842)
        sheet.insert_image(fitz.Rect(40, 780, 560, 820), stream=pix.tobytes("png"), keep_proportion=False)
    path = tmp_path / "bars.pdf"
    doc.save(path)
    doc = fitz.open(path)
    bar = ImageBlock((40, 780, 560, 820), b"x", 520, 40)
    photo = ImageBlock((40, 100, 300, 300), b"x", 260, 200)
    kept = _without_running_pictures(doc[1], [bar, photo])
    assert kept == [photo]


def test_rows_may_end_at_a_column_of_coloured_cells():
    from core.table_rebuild import _row_rule_beside_cells

    frame = (100.0, 50.0, 500.0)
    fills = [(120.0, 420.0, 500.0)]
    assert _row_rule_beside_cells((120.0, 50.0, 420.0), frame, fills)
    assert not _row_rule_beside_cells((160.0, 50.0, 420.0), frame, fills)
    assert not _row_rule_beside_cells((120.0, 200.0, 300.0), frame, fills)


# --- scanned pages in English; scanned forms -------------------------------------

FORM = FILES / "scanned_form_en.pdf"


def _ocr_result(words):
    from core.docx_converter import _OcrBox, _OcrLine, _OcrResult, _OcrWord

    return _OcrResult([_OcrLine([_OcrWord(t, _OcrBox(x, y, w, 20), c) for t, x, y, w, c in words])])


def test_english_words_are_kept_when_the_page_is_english(monkeypatch):
    from core import docx_converter

    words = [(w, 100 + i * 120, 400, 100, 95) for i, w in enumerate(["Purpose", "of", "Recovery:", "Leaving", "the", "Company"])]
    monkeypatch.setattr(docx_converter, "_recognize_png", lambda data: _ocr_result(words))
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    atoms = docx_converter._ocr_word_atoms(page)
    assert "Company" in " ".join(a.text.strip() for a in atoms)
    assert "of" in [a.text.strip() for a in atoms]  # short words stay


def test_a_page_sized_scan_is_not_a_table():
    from core.table_rebuild import classify_regions

    if not FORM.exists():
        pytest.skip("sample missing")
    kinds = [r.kind for r in classify_regions(fitz.open(FORM)[0])]
    assert "raster_table" not in kinds and "chart" not in kinds


def test_form_detection_needs_a_scan_with_rules():
    from core.faithful import looks_like_form

    if not FORM.exists():
        pytest.skip("sample missing")
    assert looks_like_form(fitz.open(FORM)[0])
    assert not looks_like_form(fitz.open(FILES / "arabic_news_scan.pdf")[1])
    assert not looks_like_form(fitz.open(RELATED)[2])


def test_words_painted_off_a_scan_take_the_paper_colour():
    from core.faithful import _scan_without_words
    from core.arabic_fixer import _Atom

    doc = fitz.open()
    page = doc.new_page(width=200, height=100)
    page.draw_rect(page.rect, color=None, fill=(0.93, 0.92, 0.88))
    page.insert_text((20, 50), "Hello", fontsize=20)
    word = _Atom("Hello ", 19, 34, 75, 54, 19, 50, 0, 20.0, False)
    picture = fitz.Pixmap(_scan_without_words(page, [word]))
    x, y = int(45 * picture.width / 200), int(45 * picture.height / 100)
    assert all(abs(a - b) <= 12 for a, b in zip(picture.pixel(x, y)[:3], (237, 235, 224)))


def test_scanned_form_becomes_separate_objects():
    from core.faithful import scan_form_page

    if not FORM.exists():
        pytest.skip("sample missing")
    from engine.tesseract_bin import find_exe

    if not find_exe():
        pytest.skip("Tesseract is not installed")
    payload = scan_form_page(fitz.open(FORM)[0])
    form = payload.form
    assert payload.background == b""  # no page picture behind the objects
    assert len(form.fields) >= 30 and len(form.checks) >= 10
    assert sum(1 for check in form.checks if check.checked) >= 2
    assert form.pictures and all(p.png for p in form.pictures)


def test_form_check_box_is_a_word_check_box():
    from core.faithful import _check_paragraph

    xml = _check_paragraph(True, 10)
    assert "w14:checkbox" in xml and 'w14:val="1"' in xml and "☒" in xml


def test_paddle_date_pieces_are_joined_in_reading_order():
    from core.paddle_ocr import PaddleWord as W, _join_dates

    words = [
        W("Invoice", 10, 10, 60, 30, 99), W("12345", 70, 11, 120, 31, 99),
        W("2028", 147, 616, 235, 640, 100), W("03", 249, 619, 301, 640, 99),
        W("- 23", 293, 622, 350, 642, 94), W("2025", 554, 623, 638, 645, 100),
    ]
    assert [w.text for w in _join_dates(words)] == ["Invoice", "12345", "2028-03-23", "2025"]


def test_paddle_plate_cut_in_two_overlapping_boxes_is_joined():
    from core.paddle_ocr import PaddleWord as W, _join_dates, _join_number_pieces

    words = [W("23", 989, 568, 1027, 597, 100), W("109", 1111, 570, 1174, 596, 100), W("74", 1162, 568, 1213, 599, 100),
             W("2028", 147, 616, 235, 640, 100), W("03", 236, 619, 280, 640, 99), W("23", 281, 622, 330, 642, 94)]
    assert [w.text for w in _join_number_pieces(_join_dates(words))] == ["23", "10974", "2028-03-23"]


def test_purpose_matches_without_dots_and_footer_is_not_a_vehicle():
    from core.excel_converter import _is_separator_vehicle, _purpose_token

    assert _purpose_token(["خصوضي"]) == "خصوصي"
    assert _purpose_token(["نفل خاص"]) == "نقل خاص"
    assert _purpose_token(["تويوتا"]) == "" and _purpose_token(["صدفي"]) == ""
    assert _is_separator_vehicle({"plate": "", "make": "الوقت", "color": "08.47.42", "date": "2026-04-06"})


def test_group_purpose_printed_low_goes_to_first_row():
    from core.excel_converter import _NONDATA_BREAK, ExtractedTable, _fill_purpose_down

    columns = ["غرض الترخيص", "رقم اللوحة", "ملاحظات"]
    rows = [["باص خاص", "11111", ""], ["", "11112", ""], ["", "", _NONDATA_BREAK], ["", "22221", ""], ["خصوصي", "22222", ""], ["", "22223", ""]]
    table = ExtractedTable(columns, rows, [], [1] * len(rows))
    _fill_purpose_down(table)
    assert [row[0] for row in table.rows if row[1]] == ["باص خاص", "باص خاص", "خصوصي", "خصوصي", "خصوصي"]


def test_blue_pen_word_is_handwriting_even_when_read_surely():
    from core.arabic_fixer import _Atom
    from core.form_objects import read_form

    document = fitz.open()
    page = document.new_page(width=300, height=120)
    page.insert_text((20, 40), "Name:", fontsize=14, color=(0, 0, 0))
    page.insert_text((90, 40), "ASIM", fontsize=16, color=(0.15, 0.2, 0.65))
    black = _Atom("Name: ", 20, 28, 62, 44, 20, 40, 0, 14.0, False)
    blue = _Atom("ASIM ", 90, 26, 135, 44, 90, 40, 0, 16.0, False)
    objects = read_form(page, [black, blue], [])
    assert id(blue) in objects.handwritten and id(black) not in objects.handwritten
