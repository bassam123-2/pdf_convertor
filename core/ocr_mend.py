# -*- coding: utf-8 -*-
"""
Mend words the page reader was unsure of, from the document's own words.

A decorative heading face (thick strokes, a rule beneath) is read with
letters swapped for look-alikes: "الشركة" comes back as "الهركة" or
"الحركة", "المادة" as "الماحة", "المشاركة" as "المهاركة". The same words
are printed many times in the body in a plain face and read there for
sure. So a doubtful word one letter away from a word the document uses
often, and never itself read for sure, is that word.

The lexicon is built per document from the words read with high
confidence, plus the Arabic ordinals that number articles and chapters
("الخامسة", "السادسة").
"""

from __future__ import annotations

import re
import threading
from collections import Counter

SURE = 95.0  # a word read at least this sure goes into the lexicon
DOUBT = 92.0  # a word read below this is a candidate for mending

_DIACRITICS = re.compile("[\u064B-\u0652\u0670\u0640]")
_ALEFS = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ى": "ي"})
_LETTERS = "ابتثجحخدذرزسشصضطظعغفقكلمنهويةءئؤ"
_PREFIXES = ("وبال", "وال", "بال", "فال", "كال", "لل", "ال", "و", "ب", "ل", "ف", "")
_EDGE = re.compile(r"^([^\u0621-\u064A]*)(.*?)([^\u0621-\u064A]*)$", re.S)

_ORDINALS = """
الأول الأولى الثاني الثانية الثالث الثالثة الرابع الرابعة الخامس الخامسة
السادس السادسة السابع السابعة الثامن الثامنة التاسع التاسعة العاشر العاشرة
الحادي الحادية عشر عشرة العشرون والعشرون الثلاثون والثلاثون الأربعون
والأربعون الخمسون والخمسون الستون والستون السبعون والسبعون الثمانون
والثمانون التسعون والتسعون المائة المادة الباب الفصل البند الفقرة
"""


def _plain(word: str) -> str:
    return _DIACRITICS.sub("", word).translate(_ALEFS)


def _core(word: str) -> tuple[str, str]:
    """The word without a clinging prefix (و، ب، ل، ال ...), and the prefix."""
    for prefix in _PREFIXES:
        if prefix and word.startswith(prefix) and len(word) - len(prefix) >= 3:
            return prefix, word[len(prefix):]
    return "", word


# Letters a reader takes for one another: the same body with other dots,
# and the closed heads (ه م ط ف ق ح ...) that a heavy heading face fills in.
_LOOKALIKE_GROUPS = (
    "بتثنيئ", "جحخ", "دذ", "رز", "سشصض", "طظ", "عغ", "فق",
    "همطظفقحخجدذةو", "شهحضصسذ", "كذدلم",
)
_LOOKALIKE = {(a, b) for group in _LOOKALIKE_GROUPS for a in group for b in group if a != b}


def _edits(word: str) -> list[tuple[str, int]]:
    """Words one look-alike letter away; the last letter (an ending) stays."""
    out = []
    for index in range(len(word) - 1):
        for letter in _LETTERS:
            if (word[index], letter) in _LOOKALIKE:
                out.append((word[:index] + letter + word[index + 1:], index))
    return out


class Lexicon:
    def __init__(self, words: list[tuple[str, float]]):
        self.sure: Counter = Counter()  # plain core -> count
        self.whole: Counter = Counter()  # plain printed word -> count
        self.surface: dict[str, Counter] = {}  # plain core -> printed spellings
        for text, conf in words:
            for token in (text or "").split():
                core_text = _EDGE.match(token).group(2)
                if len(core_text) < 3 or not re.fullmatch("[\u0621-\u064A\u0640\u064B-\u0652\u0670]+", core_text):
                    continue
                if conf < SURE:
                    continue
                self._add(core_text, 1)
                self.whole[_plain(core_text)] += 1
        for word in _ORDINALS.split():
            self._add(word, 4)
        self.ordinals = {_plain(_core(word)[1]) for word in _ORDINALS.split()}
        self._cache: dict[tuple, str | None] = {}

    def _add(self, word: str, weight: int) -> None:
        _prefix, core = _core(word)
        key = _plain(core)
        self.sure[key] += weight
        printed = core.replace("\u0640", "")
        self.surface.setdefault(key, Counter())[printed] += weight

    def __len__(self) -> int:
        return sum(self.sure.values())

    def _best(self, key: str, prefix: str = "") -> str | None:
        if (key, prefix) in self._cache:
            return self._cache[(key, prefix)]
        found = [(self.sure.get(c, 0), c, i) for c, i in _edits(key)]
        found = sorted((f for f in found if f[0]), reverse=True)
        answer = None
        if found:
            count, best, index = found[0]
            runner = found[1][0] if len(found) > 1 else 0
            # The first letter changes only to a word the document prints
            # very often (or an ordinal); others need a few sure readings.
            need = 4 if index > 0 or best in self.ordinals else 20
            # A new first letter must also make a word the document prints
            # with this prefix ("الملك" is not "الذلك").
            whole_ok = index > 0 or best in self.ordinals or not prefix or self.whole.get(_plain(prefix + best), 0) > 0
            if count >= need and runner * 3 <= count and len(key) >= 3 and whole_ok:
                answer = self.surface[best].most_common(1)[0][0]
        self._cache[(key, prefix)] = answer
        return answer

    def mend_word(self, token: str) -> str:
        lead, body, tail = _EDGE.match(token).groups()
        if len(body) < 3 or not re.fullmatch("[\u0621-\u064A]+", body):
            return token
        prefix, core = _core(body)
        key = _plain(core)
        if self.sure.get(key, 0) or self.sure.get(_plain(body), 0):
            return token  # a word the document prints for sure
        fixed = self._best(key, prefix)
        if fixed is None:
            return token
        return f"{lead}{prefix}{fixed}{tail}"

    def mend(self, text: str, conf: float) -> str:
        if conf >= DOUBT or not text:
            return text
        return " ".join(self.mend_word(token) for token in text.split(" "))


_LOCK = threading.Lock()
_ACTIVE: list[Lexicon] = []


def activate(lexicon: Lexicon | None) -> None:
    with _LOCK:
        _ACTIVE.clear()
        if lexicon is not None:
            _ACTIVE.append(lexicon)


def active() -> Lexicon | None:
    with _LOCK:
        return _ACTIVE[0] if _ACTIVE else None
