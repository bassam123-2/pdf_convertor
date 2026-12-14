# -*- coding: utf-8 -*-
"""A neat scanned letter is rebuilt with its layout, not read as plain lines."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import fitz
import pytest

from core import scan_rebuild
from core.docx_converter import TextBlock, WordOptions, _definition_weights, convert_arabic_pdf_to_docx
from core.html_layout import _flow_together
from core.paddle_ocr import PaddleWord, _english_i, _lower_small_words
from core.table_rebuild import _sample_fills


def _paddle_ready() -> bool:
    try:
        from core import paddle_ocr

        return bool(paddle_ocr.available())
    except Exception:
        return False


def _letter(path: Path) -> Path:
    """A one-page office letter, printed and scanned: only a picture."""
    source = fitz.open()
    page = source.new_page(width=595, height=842)
    page.draw_rect(fitz.Rect(30, 36, 568, 98), color=None, fill=(0.07, 0.13, 0.2))
    page.insert_text((70, 72), "NORTHWIND TRADING", fontname="hebo", fontsize=12, color=(1, 1, 1))
    page.insert_text((420, 72), "QUALITY FIRST", fontname="helv", fontsize=10, color=(0.85, 0.85, 0.87))
    page.draw_rect(fitz.Rect(56, 112, 260, 130), color=None, fill=(0.7, 0.17, 0.2))
    page.insert_text((62, 125), "March 3rd 2026", fontname="hebo", fontsize=10, color=(1, 1, 1))
    top, rows = 150.0, [("TO:", "The Board Secretary, for circulation to all members"),
                        ("SUBJECT:", "Review of the internal audit charter and its scope")]
    for index, (label, value) in enumerate(rows):
        y = top + index * 26
        page.insert_text((62, y + 16), label, fontname="hebo", fontsize=10)
        page.insert_text((130, y + 16), value, fontname="helv", fontsize=10)
    for index in range(len(rows) + 1):
        y = top + index * 26
        page.draw_line((56, y), (530, y), color=(0.55, 0.6, 0.65), width=1)
    for x in (56, 122, 530):
        page.draw_line((x, top), (x, top + 26 * len(rows)), color=(0.55, 0.6, 0.65), width=1)
    body = [
        "We have reviewed the charter with the committee and the management team. We",
        "therefore ask the board to arrange the annual review under the charter, led by the",
        "committee with management consulted as the charter provides, before the year end.",
    ]
    for index, line in enumerate(body):
        page.insert_text((56, 270 + index * 15), line, fontname="helv", fontsize=10)
    page.insert_text((56, 330), "1.", fontname="hebo", fontsize=10)
    page.insert_text((72, 330), "Separate roles.", fontname="hebo", fontsize=10)
    page.insert_text((150, 330), "The group sets the standards through a function separate from", fontname="helv", fontsize=10)
    page.insert_text((72, 345), "internal audit, and management owns the resources and the operations.", fontname="helv", fontsize=10)
    picture = page.get_pixmap(dpi=200).tobytes("png")
    scanned = fitz.open()
    sheet = scanned.new_page(width=595, height=842)
    sheet.insert_image(sheet.rect, stream=picture)
    scanned.save(path)
    return path


@pytest.mark.skipif(not _paddle_ready(), reason="PaddleOCR models are not available")
def test_neat_scanned_letter_keeps_its_layout(tmp_path):
    pdf = _letter(tmp_path / "letter.pdf")
    out = tmp_path / "letter.docx"
    info = convert_arabic_pdf_to_docx(pdf, out, options=WordOptions(mode="editable", fit_a4=True, direction="auto"))
    assert any("rebuilt from its picture" in note for note in info["retries"])
    xml = zipfile.ZipFile(out).read("word/document.xml").decode("utf-8")
    text = re.sub(r"<[^>]+>", "", xml)
    # The masthead, the date bar and the ruled grid are tables, not loose lines.
    assert xml.count("<w:tbl>") >= 3
    assert "NORTHWIND TRADING" in text and "SUBJECT:" in text and "March 3rd 2026" in text
    # The navy bar stays navy (not black); the type is the office sans face.
    fills = set(re.findall(r'w:fill="([0-9A-F]{6})"', xml))
    assert "000000" not in fills and any(fill.startswith(("1", "2")) for fill in fills)
    assert 'w:ascii="Calibri"' in xml
    assert "Separate roles." in text


def test_bold_lead_in_is_its_own_run():
    from types import SimpleNamespace

    from core.flow_layout import _styled_runs

    chunks = [SimpleNamespace(text=t, bold=b, color="000000") for t, b in
              [("1.", True), (" ", True), ("Separate", True), (" ", True), ("roles.", True), (" ", False), ("The", False), (" ", False), ("group", False)]]
    runs = _styled_runs(chunks)
    assert [(text.strip(), bold) for text, bold, _colour in runs] == [("1. Separate roles.", True), ("The group", False)]
    assert _styled_runs([SimpleNamespace(text="plain", bold=False, color="")]) == []


def test_arabic_or_thin_pages_are_not_rebuilt():
    words = [scan_rebuild._Word("كلمة", 0, 0, 10, 10, 95) for _ in range(40)]
    assert not scan_rebuild.worth_rebuilding(words)[0]
    assert not scan_rebuild.worth_rebuilding(words[:5])[0]


def test_grid_lines_are_joined_straightened_and_closed():
    rules = [
        (56.0, 100.0, 300.0, 100.0, 1.0, (0, 0, 0)),
        (304.0, 100.5, 530.0, 100.5, 1.0, (0, 0, 0)),  # the same line, broken by a faint stretch
        (56.0, 150.0, 530.0, 150.0, 1.0, (0, 0, 0)),
        (56.0, 200.0, 490.0, 200.0, 1.0, (0, 0, 0)),  # stops short of the frame
        (56.0, 100.0, 56.0, 200.0, 1.0, (0, 0, 0)),
        (121.0, 100.0, 121.0, 150.0, 1.0, (0, 0, 0)),  # lost its lower half
        (530.0, 100.0, 530.0, 200.0, 1.0, (0, 0, 0)),
        (57.0, 260.0, 530.0, 260.0, 1.0, (0, 0, 0)),  # a heading's underline below the grid
    ]
    tidy = scan_rebuild._tidy_rules(rules)
    across = sorted(r for r in tidy if abs(r[1] - r[3]) < 0.5)
    down = sorted(r for r in tidy if abs(r[0] - r[2]) < 0.5)
    assert len([r for r in across if 99 <= r[1] <= 101]) == 1
    assert all(abs(r[2] - 530.0) < 0.6 for r in across if r[1] < 250)
    middle = next(r for r in down if 120 <= r[0] <= 122)
    assert middle[3] == pytest.approx(200.0)  # runs on to the grid's bottom, not to the underline
    assert all(r[3] <= 200.5 for r in down)


def test_cell_shading_is_the_cells_own_colour_not_a_letter():
    document = fitz.open()
    page = document.new_page(width=300, height=200)
    page.draw_rect(fitz.Rect(10, 10, 290, 40), color=None, fill=(0.1, 0.15, 0.3))
    page.insert_text((14, 60), "Black words in a white cell", fontname="helv", fontsize=14)
    fills = _sample_fills(page, (10, 10, 290, 80), [["a"], ["b"]], [280.0], [30.0, 40.0])
    assert fills[0][0] and fills[0][0] != "000000"
    assert fills[1][0] == ""


def test_label_column_keeps_its_drawn_width():
    rows = [["TO:", "The Board Secretary, for circulation"], ["CC:", "The Chair of the Board"], ["SUBJECT:", "Review of the charter"]]
    assert _definition_weights(rows, [62.0, 412.0], 2) is None
    arabic = [["المادة", "نص طويل يشرح المادة"], ["البند", "نص آخر"]]
    assert _definition_weights(arabic, [62.0, 412.0], 2) == [30.0, 70.0]


def test_list_item_ends_where_the_next_line_steps_out():
    item = TextBlock("paragraph", (56, 300, 500, 312), "3. Note the protocol in the Annex.", 10, False, "left")
    after = TextBlock("paragraph", (50, 314, 520, 326), "Alissa Auto remains committed to a strong function.", 10, False, "left")
    assert not _flow_together(item, after)
    wrapped = TextBlock("paragraph", (70, 314, 520, 326), "consulted as the charter provides.", 10, False, "left")
    assert _flow_together(item, wrapped)


def test_capital_i_read_as_one_and_small_words_read_as_capitals():
    words = [PaddleWord("2. Audit engagements. 1nternal Audit sets", 0, 0, 300, 12, 99.0)]
    assert _english_i(words)[0].text.endswith("Internal Audit sets")
    line = [
        PaddleWord("request", 0, 0, 40, 12, 99.0),
        PaddleWord("IS", 42, 3, 48, 9, 99.0),
        PaddleWord("tabled", 50, 0, 80, 12, 99.0),
    ]
    assert [w.text for w in _lower_small_words(line)] == ["request", "is", "tabled"]
    acronym = [PaddleWord("the", 0, 0, 20, 12, 99.0), PaddleWord("UK", 22, 0, 36, 12, 99.0), PaddleWord("office", 38, 0, 70, 12, 99.0)]
    assert [w.text for w in _lower_small_words(acronym)][1] == "UK"


def test_numbered_lead_ins_share_their_weight():
    from core.scan_rebuild import _lead_span, _set_lead, _Word

    def row(*texts):
        out, x = [], 10.0
        for text in texts:
            out.append(_Word(text=text, x0=x, y0=10, x1=x + 6 * len(text), y1=20, conf=99))
            x += 6 * len(text) + 4
        return out

    item = row("4.", "Deadlines", "and", "priorities.", "The", "CEO", "sets")
    assert _lead_span(item) == (1, 4)
    _set_lead(item, (1, 4), True)
    assert [w.bold for w in item] == [True, True, True, True, False, False, False]
    # A sentence that runs past six words has no lead-in.
    assert _lead_span(row("1.", "Table", "this", "request", "at", "the", "next", "Board", "meeting.", "Now")) is None
