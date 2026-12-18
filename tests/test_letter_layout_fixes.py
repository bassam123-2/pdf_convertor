"""Small reading-order fixes found on a committee decision letter."""

from core.arabic_fixer import _Atom, _ltr_in_rtl, _rtl_from_visual, _split_wide_gaps, _standalone_text, _unmirror_line


def _atom(text: str, x0: float, x1: float) -> _Atom:
    return _Atom(text, x0, 0.0, x1, 10.0, x0, 8.0, 0, 10.0, False)


def test_brackets_stored_as_seen_are_turned_round():
    assert _unmirror_line("بعد الإطلاع على خطاب )المرفق(") == "بعد الإطلاع على خطاب (المرفق)"
    assert _unmirror_line("قدره )90,000( تسعون") == "قدره (90,000) تسعون"


def test_brackets_read_right_and_lone_list_brackets_stay():
    assert _unmirror_line("قدره (90,000) تسعون") == "قدره (90,000) تسعون"
    assert _unmirror_line("أ) البند الأول") == "أ) البند الأول"


def test_list_number_on_the_right_reads_number_first():
    assert _standalone_text("-1") == "1-"
    assert _standalone_text(".2") == "2."
    assert _standalone_text("2026/12/10") == "2026/12/10"


def test_colon_and_date_far_apart_are_split():
    atoms = [_atom(":", 10, 13)] + [_atom(c, 40 + 5 * i, 45 + 5 * i) for i, c in enumerate("2026")]
    pieces = _split_wide_gaps([(False, atoms)])
    assert [alone for _, _, alone in pieces] == [True, True]


def test_dot_leader_reads_between_title_and_page_number():
    # A contents line painted "27 ........ تعريفات": the number and the dots
    # are one left-to-right run. Read right to left, the dots come before the
    # number, not after it ("تعريفات 27 ......" was written before).
    atoms = [_atom("2", 10, 15), _atom("7", 15, 20), _atom(" ", 20, 22)]
    atoms += [_atom(".", 40 + 3 * i, 43 + 3 * i) for i in range(20)]
    pieces = _split_wide_gaps([(False, atoms)])
    assert len(pieces) == 2 and all(alone for _, _, alone in pieces)
    title = _Atom("تعريفات", 110, 0.0, 150, 10.0, 110, 8.0, 1, 10.0, False)
    line = _rtl_from_visual(atoms + [title])
    assert line.split() == ["تعريفات", "." * 20, "27"]
    leading = [_atom(" ", 5, 8)] + atoms
    assert _ltr_in_rtl(leading) == leading


def test_numbers_with_a_point_are_not_cut():
    atoms = [_atom(c, 10 + 5 * i, 15 + 5 * i) for i, c in enumerate("1.5")]
    pieces = _split_wide_gaps([(False, atoms)])
    assert len(pieces) == 1


def test_space_on_the_right_of_a_number_reads_before_it():
    atoms = [_atom("2", 10, 15), _atom("0", 15, 20), _atom(" ", 20, 23)]
    assert "".join(atom.text for atom in _ltr_in_rtl(atoms)) == " 20"


def _rtl(text: str, x0: float, x1: float) -> _Atom:
    return _Atom(text, x0, 0.0, x1, 10.0, x0, 8.0, 1, 10.0, False)


def test_arabic_indic_number_keeps_its_digit_order():
    # Painted left to right "(٣٦/م)": the decree is م/٣٦, read from the
    # number's left end. Turned round with the letters it became ٦٣.
    atoms = [_atom(")", 10, 13), _rtl("٣", 13, 18), _rtl("٦", 18, 23), _atom("/", 23, 26), _rtl("م", 26, 32), _atom("(", 32, 35)]
    atoms.append(_rtl("رقم", 40, 60))
    assert _rtl_from_visual(atoms).replace(" ", "") == "رقم(م/٣٦)"


def test_digits_of_two_levels_stay_one_number():
    atoms = [_atom(c, 10 + 5 * i, 15 + 5 * i) for i, c in enumerate("202")] + [_rtl("٦", 25, 30), _atom(" ", 30, 34)]
    atoms.append(_rtl("العام", 40, 60))
    assert _rtl_from_visual(atoms).split() == ["العام", "202٦"]


def test_marks_around_an_english_word_stay_with_the_arabic():
    atoms = [_atom(" ", 5, 7), _atom(")", 7, 10)] + [_atom(c, 10 + 5 * i, 15 + 5 * i) for i, c in enumerate("CFC")]
    atoms += [_atom("(", 25, 28), _atom(" ", 28, 30), _atom(":", 30, 32), _rtl("الإلكتروني", 32, 80)]
    atoms.insert(0, _rtl("في", 0, 5))
    assert _rtl_from_visual(atoms) == "الإلكتروني: (CFC) في"


def test_an_arabic_indic_date_keeps_its_parts_in_order():
    # Drawn left to right as the page shows it: ١٤١٤/٠٢/١٥ then هـ on its left.
    atoms = [_rtl("هـ", 4, 14), _rtl(" ", 14, 17)]
    atoms += [_rtl(char, 17 + index * 6, 23 + index * 6) for index, char in enumerate("١٤١٤/٠٢/١٥")]
    assert _rtl_from_visual(atoms).replace(" ", "") == "١٤١٤/٠٢/١٥هـ"
