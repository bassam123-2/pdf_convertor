# -*- coding: utf-8 -*-
"""Forms, certificates and letterheads: a page-sized picture with text typed over it."""

from __future__ import annotations

import fitz
from PIL import Image

from core.faithful import _overfull_arabic_text
from core.font_repair import _fold
from core.page_strategy import classify_page
from core.paddle_ocr import _indic_number
from core.text_verify import _number_in
from core import table_rebuild


def _form_page(tmp_path):
    from PIL import ImageDraw

    # The form itself is printed in the picture: ruled lines and labels.
    picture = tmp_path / "form.png"
    form = Image.new("RGB", (600, 850), (250, 248, 240))
    pen = ImageDraw.Draw(form)
    for row in range(40):
        pen.line((40, 60 + row * 19, 560, 60 + row * 19), fill=(40, 40, 40), width=1)
        pen.text((450, 46 + row * 19), f"Label {row}", fill=(0, 0, 0))
    form.save(picture)
    document = fitz.open()
    page = document.new_page(width=595, height=842)
    page.insert_image(page.rect, filename=str(picture))
    for row in range(6):
        page.insert_text((60, 120 + row * 40), f"Field {row}: value number {row * 1111}", fontsize=11)
    return document, page


def test_text_typed_over_a_page_picture_is_kept_faithful(tmp_path):
    document, page = _form_page(tmp_path)
    plan = classify_page(page, default_mode="editable")
    assert plan.strategy == "faithful"
    assert "full-page picture" in plan.reason
    document.close()


def test_a_letterhead_under_every_page_is_not_a_form(tmp_path):
    # The same plain picture under each page is a letterhead: the text flows.
    picture = tmp_path / "letterhead.png"
    Image.new("RGB", (600, 850), (250, 248, 240)).save(picture)
    document = fitz.open()
    for _ in range(2):
        page = document.new_page(width=595, height=842)
        page.insert_image(page.rect, filename=str(picture))
        page.insert_text((60, 120), "A line of body text that is long enough to count here.", fontsize=11)
    assert "full-page picture" not in classify_page(document[0], default_mode="editable").reason
    document.close()


def test_page_picture_under_text_is_never_a_chart(tmp_path):
    document, page = _form_page(tmp_path)
    regions = table_rebuild.classify_regions(page)
    assert not table_rebuild.chart_boxes(regions)
    assert any("background" in region.reason for region in regions)
    document.close()


def test_digits_alone_are_not_a_doubled_word():
    assert not _overfull_arabic_text("١٠٠٠٠٠٠٠٠", 40.0, 10.0)
    assert not _overfull_arabic_text("١٠٠٠٠٠٠٠٠ ريال", 60.0, 10.0)


def test_rial_sign_reads_as_the_word_rial():
    assert _fold("\uFDFC") == "ريال"


def test_ocr_look_alikes_in_arabic_indic_numbers():
    assert _indic_number("٧..١٤٥٥٣.٧") == "٧٠٠١٤٥٥٣٠٧"
    assert _indic_number("loI٨.I") == "١٥١٨٠١"
    # A single decimal point is a decimal point, and words are left alone.
    assert _indic_number("سنة ١.٥") == "سنة ١.٥"
    assert _indic_number("Invoice") == "Invoice"


def test_number_check_allows_slash_and_dot_zero_but_not_a_turned_date():
    # The check compares plain digits: ١٤٤٤/٠٢/٠٩ is 1444/02/09.
    plain = "date 1444/02/09 and number 7001455307"
    numbers = ["1444/02/09", "7001455307"]
    assert _number_in("1444102109", numbers, plain)  # each slash read as ١
    assert _number_in("71455037", numbers, plain)  # zeros drawn as dots not seen
    assert not _number_in("09021444", numbers, plain)  # the date turned round
    assert not _number_in("7001455370", numbers, plain)
