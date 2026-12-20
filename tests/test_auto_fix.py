# -*- coding: utf-8 -*-
import io

import fitz
from docx import Document

from core import auto_fix
from core.auto_fix import Fix
from core.text_verify import Mismatch, PageVerdict


def _docx(*paragraphs: str) -> bytes:
    document = Document()
    for text in paragraphs:
        document.add_paragraph(text)
    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


def _text(data: bytes) -> list[str]:
    return [p.text for p in Document(io.BytesIO(data)).paragraphs]


def test_a_turned_around_number_is_turned_back():
    assert auto_fix._turned_back("2202", "2022") == "2022"
    assert auto_fix._turned_back("2022/1/12", "1212022") == "12/1/2022"
    assert auto_fix._turned_back("2022", "9999") == ""


def test_a_word_is_changed_only_where_it_stands_once():
    data = _docx("المبلغ 2202 ريال", "تاريخ العقد")
    fixed, done = auto_fix.apply(data, [Fix(1, (0, 0, 1, 1), "2202", "2022", "number")])
    assert len(done) == 1 and _text(fixed)[0] == "المبلغ 2022 ريال"
    twice = _docx("العقد 2202", "العقد 2202")
    same, done = auto_fix.apply(twice, [Fix(1, (0, 0, 1, 1), "2202", "2022", "number")])
    assert not done and same == twice


def test_a_broken_spelling_is_mended_everywhere_from_the_document():
    data = _docx("التشغيل التجريٮى للعملاء", "استمرار التشغيل التجريٮى", "الربط التجريبي")
    page = fitz.open()
    page.new_page()
    verdict = PageVerdict(1, checked=5, agreed=4)
    verdict.mismatches = [Mismatch(1, "التجريبي", "التجريٮى", "word", (10, 10, 60, 20), 95.0)]
    everything = "\n".join(_text(data))
    fixes = auto_fix.plan(page, [verdict], everything)
    assert [(f.before, f.after, f.kind) for f in fixes] == [("التجريٮى", "التجريبي", "glyph")]
    fixed, done = auto_fix.apply(data, fixes)
    assert _text(fixed)[:2] == ["التشغيل التجريبي للعملاء", "استمرار التشغيل التجريبي"]
    auto_fix.settled([verdict], done)
    assert not verdict.mismatches and verdict.agreed == 5


def test_a_far_word_is_never_swapped_in():
    page = fitz.open()
    page.new_page()
    verdict = PageVerdict(1, checked=5, agreed=4)
    # The check paired two unlike words; nothing is changed.
    verdict.mismatches = [Mismatch(1, "تجهيز", "حتى", "word", (10, 10, 60, 20), 99.0)]
    assert auto_fix.plan(page, [verdict], "تجهيز المتطلبات حتى النهاية") == []


def test_a_page_stored_on_its_side_is_read_upright(tmp_path):
    from core.pdf_loader import open_document

    document = fitz.open()
    # As a landscape sheet printed to PDF: a portrait page, its text set
    # bottom to top, and a quarter turn to show it upright.
    page = document.new_page(width=595, height=842)
    page.insert_text((100, 700), "Pilot plan timeline", fontsize=14, rotate=90)
    page.set_rotation(90)
    assert page.get_text("dict")["blocks"][0]["lines"][0]["dir"] != (1.0, 0.0)
    path = tmp_path / "turned.pdf"
    document.save(path)
    opened = open_document(path)
    assert opened[0].rotation == 0
    line = opened[0].get_text("dict")["blocks"][0]["lines"][0]
    assert line["dir"] == (1.0, 0.0)
