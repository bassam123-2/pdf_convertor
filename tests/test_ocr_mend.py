# -*- coding: utf-8 -*-
from core.ocr_mend import Lexicon


def _lexicon():
    body = ["الشركة"] * 30 + ["للشركة"] * 10 + ["المادة"] * 6 + ["عليها"] * 5 + ["عليه"] * 5 + ["حاجة", "ذلك"] * 12
    return Lexicon([(word, 99.0) for word in body])


def test_a_doubtful_heading_word_is_mended_from_the_document():
    lexicon = _lexicon()
    assert lexicon.mend("الهركة", 80) == "الشركة"
    assert lexicon.mend("الحركة", 80) == "الشركة"
    assert lexicon.mend("الماحة", 80) == "المادة"
    assert lexicon.mend("الحامسة", 80) == "الخامسة"  # an ordinal


def test_sure_words_and_real_endings_are_left_alone():
    lexicon = _lexicon()
    assert lexicon.mend("الهركة", 99) == "الهركة"  # read for sure
    assert lexicon.mend("عليها", 80) == "عليها"  # a word the document prints
    assert lexicon.mend("حالة", 80) == "حالة"  # ل and ج do not look alike
    assert lexicon.mend("الملك", 80) == "الملك"  # never "الذلك"
