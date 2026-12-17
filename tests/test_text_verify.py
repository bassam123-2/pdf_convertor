# -*- coding: utf-8 -*-
"""The picture check reports numbers and words that Word does not have."""

import fitz

from core import text_verify


def _page_with_words(words: list[str]):
    document = fitz.open()
    page = document.new_page(width=400, height=600)
    seen = []
    y = 120.0
    for index, word in enumerate(words):
        x = 40.0 + (index % 6) * 55.0
        if index and index % 6 == 0:
            y += 20.0
        page.insert_text((x, y), word, fontsize=11)
        box = fitz.Rect(x, y - 9, x + 6.2 * len(word), y + 2)
        seen.append((word, box, 99.0))
    return document, page, seen


BODY = ["Decree", "number", "36", "dated", "1442/4/11", "about"] + ["risk", "banks", "should", "report", "every", "quarter"] * 4


def test_matching_text_has_nothing_to_report():
    _document, page, seen = _page_with_words(BODY)
    verdict = text_verify.check_page(page, " ".join(BODY), 1, words=seen)
    assert verdict.mismatches == []
    assert verdict.rate == 1.0
    assert not verdict.weak


def test_a_reversed_number_is_reported():
    _document, page, seen = _page_with_words(BODY)
    written = " ".join(BODY).replace("36", "63")
    verdict = text_verify.check_page(page, written, 1, words=seen)
    kinds = [(item.kind, item.seen, item.written) for item in verdict.mismatches]
    assert ("reversed_number", "36", "63") in kinds


def test_a_date_in_reversed_parts_is_reported():
    _document, page, seen = _page_with_words(BODY)
    written = " ".join(BODY).replace("1442/4/11", "11/4/1442")
    verdict = text_verify.check_page(page, written, 1, words=seen)
    assert any(item.kind == "reversed_number" and item.seen == "1442/4/11" for item in verdict.mismatches)


def test_an_arabic_indic_number_matches_its_western_digits():
    _document, page, seen = _page_with_words(BODY)
    written = " ".join(BODY).replace("36", "٣٦")
    verdict = text_verify.check_page(page, written, 1, words=seen)
    assert verdict.mismatches == []


def test_a_page_of_garbled_text_is_weak():
    _document, page, seen = _page_with_words(BODY)
    written = " ".join("x" + word[::-1] + "q" for word in BODY)
    verdict = text_verify.check_page(page, written, 1, words=seen)
    assert verdict.weak


def test_words_away_from_the_text_layer_are_not_checked():
    _document, page, seen = _page_with_words(BODY)
    logo = ("Bank", fitz.Rect(300, 500, 340, 515), 99.0)
    verdict = text_verify.check_page(page, " ".join(BODY), 1, words=seen + [logo])
    assert verdict.mismatches == []


def test_only_dots_apart_is_ocr_noise_on_a_healthy_page():
    arabic = ["الشركة", "وشرائها", "العقود", "والوثائق", "كافة", "أنواع"] * 4
    _document, page, seen = _page_with_words(["w" * len(word) for word in arabic])
    seen = [(word, box, score) for word, (_text, box, score) in zip(arabic, seen)]
    seen[1] = ("وشرانها", seen[1][1], 99.0)
    verdict = text_verify.check_page(page, " ".join(arabic), 1, words=seen)
    assert verdict.mismatches == []


def test_a_page_can_be_read_from_its_picture(tmp_path):
    import pytest

    if not text_verify.available():
        pytest.skip("OCR models are not installed")
    from core.docx_converter import WordOptions, read_word_build

    source = tmp_path / "page.pdf"
    document = fitz.open()
    page = document.new_page(width=595, height=842)
    for line in range(12):
        page.insert_text((60, 120 + line * 24), f"Clause {line + 1} applies to every member of the board", fontsize=13)
    document.save(source)
    plain = read_word_build(source, "", WordOptions(mode="editable"))
    assert plain.pages[0].kind == "digital"
    pictured = read_word_build(source, "", WordOptions(mode="editable", picture_pages=(1,)))
    assert pictured.pages[0].kind == "scan"
    assert "board" in text_verify.page_text(pictured.pages[0])
