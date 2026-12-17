"""Dates inside Arabic text are written so Word shows them as printed."""

from docx import Document
from docx.oxml.ns import qn

from core import docx_converter as dc


def test_a_date_in_a_right_to_left_run_gets_its_own_left_to_right_run():
    word = Document()
    paragraph = word.add_paragraph()
    run = paragraph.add_run("وتاريخ 1442/4/11هـ، رقم (م/٣٦)")
    dc._set_run_font(run, 12.0, False)
    dc._numbers_left_to_right(word)
    runs = paragraph._p.findall(qn("w:r"))
    texts = ["".join(t.text for t in r.findall(qn("w:t"))) for r in runs]
    assert "".join(texts) == "وتاريخ 1442/4/11هـ، رقم (م/٣٦)"
    date = runs[texts.index("1442/4/11")]
    assert date.find(qn("w:rPr")).find(qn("w:rtl")) is None
    assert all(r.find(qn("w:rPr")).find(qn("w:rtl")) is not None for r, t in zip(runs, texts) if t != "1442/4/11")
