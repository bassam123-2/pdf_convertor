"""The automatic font: the PDF's own family when installed, else Times New Roman."""

from types import SimpleNamespace

import pytest

from core import docx_converter as dc
from core import font_catalog


@pytest.fixture
def installed(monkeypatch):
    families = {"sakkalmajalla": ("Sakkal Majalla", True), "garamond": ("Garamond", False)}

    def key(name):
        return font_catalog._key(name).replace("bold", "")

    monkeypatch.setattr(font_catalog, "installed_name", lambda name: families.get(key(name), ("", False))[0])
    monkeypatch.setattr(
        font_catalog,
        "choose_font",
        lambda name, flags=0: SimpleNamespace(family=families.get(key(name), ("Arial", False))[0] or "Arial",
                                              exact=key(name) in families),
    )
    monkeypatch.setattr(font_catalog, "find_face", lambda name, bold=False, italic=False: name)
    monkeypatch.setattr(font_catalog, "covers", lambda face, char: families.get(key(face), ("", False))[1])


def _auto(fixed=""):
    return dc._FONT.set(fixed), dc._AUTO.set(True)


def _reset(tokens):
    dc._FONT.reset(tokens[0])
    dc._AUTO.reset(tokens[1])


def test_the_default_option_is_automatic():
    assert dc.WordOptions().font == dc.AUTO_FONT


def test_installed_pdf_font_is_kept(installed):
    tokens = _auto()
    try:
        assert dc.written_family("Sakkal Majalla", "المملكة") == "Sakkal Majalla"
        assert dc.written_family("SakkalMajalla-Bold", "المملكة") == "Sakkal Majalla"
    finally:
        _reset(tokens)


def test_missing_font_falls_back_to_times(installed):
    tokens = _auto()
    try:
        assert dc.written_family("FrutigerLTArabic-55Roman", "دليل") == "Times New Roman"
        assert dc.written_family("", "دليل") == "Times New Roman"
    finally:
        _reset(tokens)


def test_latin_only_font_is_not_used_for_arabic(installed):
    tokens = _auto()
    try:
        assert dc.written_family("Garamond", "Contents") == "Garamond"
        assert dc.written_family("Garamond", "المحتويات") == "Times New Roman"
    finally:
        _reset(tokens)


def test_block_font_reaches_runs_written_without_a_family(installed):
    tokens = _auto()
    source = dc.SOURCE_FONT.set("Sakkal Majalla")
    try:
        assert dc.output_fonts() == ("Sakkal Majalla", "Sakkal Majalla")
    finally:
        dc.SOURCE_FONT.reset(source)
    try:
        assert dc.output_fonts() == ("Times New Roman", "Times New Roman")
    finally:
        _reset(tokens)


def test_a_chosen_font_wins(installed):
    font = dc._FONT.set("Arial")
    try:
        assert dc.written_family("Sakkal Majalla", "المملكة") == "Arial"
        assert dc.output_fonts() == ("Arial", "Arial")
    finally:
        dc._FONT.reset(font)
