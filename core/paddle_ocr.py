# -*- coding: utf-8 -*-
"""
PaddleOCR (run through RapidOCR on ONNX Runtime): the first reader for
pictures of pages, on any computer, without the internet.

On scanned registers it read 197 of 198 plate numbers and 188 of 193
makes where Tesseract read 117 and 71, and it needs no Windows language
pack. The models ship with the tool in ocr_models/:

    multi_PP-OCRv3_det_mobile.onnx   where the words are
    arabic_PP-OCRv5_rec_mobile.onnx  Arabic (with digits and Latin letters)
    en_PP-OCRv5_rec_mobile.onnx      English pages

Words come back in logical order (the Arabic model writes each word from
the left), and a date read in pieces ("2027" "04" "21") is joined again.
`PDF_TOOL_PADDLE=0` turns it off.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import sys
import threading
from dataclasses import dataclass
from pathlib import Path

_ARABIC = re.compile(r"[؀-ۿݐ-ݿﭐ-﷿ﹰ-﻿]")
_ENGINES: dict[str, object] = {}
_LOCK = threading.Lock()
_MEMORY: dict[str, list] = {}
# Change it when the reading changes (models, word joining), so old words are not reused.
_MODEL_STAMP = b"v5-mobile-16"


@dataclass
class PaddleWord:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    score: float  # 0-100


def models_dir() -> Path | None:
    candidates = []
    override = os.environ.get("PDF_TOOL_OCR_MODELS", "").strip()
    if override:
        candidates.append(Path(override))
    meipass = getattr(sys, "_MEIPASS", "")
    if meipass:
        candidates.append(Path(meipass) / "ocr_models")
    candidates.append(Path(__file__).resolve().parent.parent / "ocr_models")
    for folder in candidates:
        if (folder / "multi_PP-OCRv3_det_mobile.onnx").is_file():
            return folder
    return None


def available() -> bool:
    if os.environ.get("PDF_TOOL_PADDLE", "1") == "0":
        return False
    if models_dir() is None:
        return False
    try:
        import onnxruntime  # noqa: F401
        import rapidocr  # noqa: F401
    except Exception:
        return False
    return True


def _thread_share() -> int:
    """
    Threads for one reader. Pages are read in several processes at once:
    each takes its share of the processor, not all of it.
    """
    cpus = os.cpu_count() or 2
    try:
        workers = int(os.environ.get("PDF_TOOL_WORKERS", "") or 0)
    except ValueError:
        workers = 0
    if workers <= 0:
        import multiprocessing

        workers = 1
        if multiprocessing.parent_process() is not None:
            try:
                from engine.resources import worker_count

                workers = worker_count(64)
            except Exception:
                workers = max(1, cpus // 2)
    return max(1, min(cpus, cpus // workers))


def _quiet_threads() -> None:
    """
    ONNX Runtime threads keep spinning after a read, waiting for the next
    one; Tesseract, started next in the same process, then gets no
    processor time (a 2 s read took 60 s and timed out). Spinning is off.
    """
    try:
        from rapidocr.inference_engine.onnxruntime import main as ort_main
    except Exception:
        return
    holder = ort_main.OrtInferSession
    if getattr(holder, "_pdf_tool_quiet", False):
        return
    original = holder._init_sess_opts

    def init(cfg):
        options = original(cfg)
        try:
            options.add_session_config_entry("session.intra_op.allow_spinning", "0")
            options.add_session_config_entry("session.inter_op.allow_spinning", "0")
        except Exception:
            pass
        return options

    holder._init_sess_opts = staticmethod(init)
    holder._pdf_tool_quiet = True


def _engine(language: str):
    """One engine per language, built once (loading a model takes a second)."""
    key = "en" if language.lower().startswith("en") else "ar"
    with _LOCK:
        if key in _ENGINES:
            return _ENGINES[key]
        folder = models_dir()
        if folder is None:
            return None
        recogniser = folder / ("en_PP-OCRv5_rec_mobile.onnx" if key == "en" else "arabic_PP-OCRv5_rec_mobile.onnx")
        if not recogniser.is_file():
            return None
        try:
            from rapidocr import RapidOCR

            _quiet_threads()
            threads = _thread_share()
            engine = RapidOCR(params={
                "Det.model_path": str(folder / "multi_PP-OCRv3_det_mobile.onnx"),
                "Rec.model_path": str(recogniser),
                "Global.use_cls": False,
                "Global.log_level": "error",
                "EngineConfig.onnxruntime.intra_op_num_threads": threads,
                "EngineConfig.onnxruntime.inter_op_num_threads": 1,
            })
        except Exception:
            engine = None
        _ENGINES[key] = engine
        return engine


_INDIC = "\u0660-\u0669\u06F0-\u06F9"
_LOOKALIKE = str.maketrans({"I": "\u0661", "l": "\u0661", "|": "\u0661", "i": "\u0661", "o": "\u0665", "O": "\u0665"})
_INDIC_RUN = re.compile(rf"[{_INDIC}Il|ioO](?:[{_INDIC}Il|ioO.]*[{_INDIC}Il|ioO])?")


def _indic_number(text: str) -> str:
    """
    An Arabic-Indic number as the picture shows it.

    The Arabic zero is a small dot or diamond, which OCR reads as "."; one
    and five look like Latin I and o. Inside a run of Arabic-Indic digits
    (at least two real ones, no other letters) they are the digits. A lone
    dot may be a decimal point and stays; two or more dots are zeros.
    """
    whole = _INDIC_RUN.fullmatch(text) is not None

    def fix(match: re.Match) -> str:
        piece = match.group(0)
        # Two real digits, or one when the whole word is this number.
        if len(re.findall(f"[{_INDIC}]", piece)) < (1 if whole else 2):
            return piece
        mapped = piece.translate(_LOOKALIKE)
        # One dot may be a decimal point; two or more, or a dot in a number
        # whose other digits OCR also misread, are zeros.
        if piece.count(".") >= 2 or mapped != piece:
            mapped = mapped.replace(".", "\u0660")
        return mapped

    return _INDIC_RUN.sub(fix, text)


def _logical(text: str) -> str:
    """The Arabic model writes a word from its left end: turn it round."""
    text = _indic_number(text.strip())
    if not _ARABIC.search(text):
        return text
    # Digit runs inside an Arabic piece were read left to right already.
    pieces = re.split(r"(\d+(?:[.,/:-]\d+)*)", text[::-1])
    return "".join(piece[::-1] if re.fullmatch(r"\d+(?:[.,/:-]\d+)*", piece or "") else piece for piece in pieces)


_PIECE = re.compile(r"[-\s./]*\d{1,4}(?:[-\s./]+\d{1,4})*[-\s./]*")
_DATE_SHAPES = ([4, 2, 2], [2, 2, 4], [4, 1, 2], [4, 2, 1], [1, 2, 4], [2, 1, 4], [4, 1, 1], [1, 1, 4])


def _groups(text: str) -> list[str]:
    return re.findall(r"\d+", text)


def _join_number_pieces(words: list[PaddleWord]) -> list[PaddleWord]:
    """
    "109" "74", touching or overlapping on one line, is the number 10974.

    The detector sometimes cuts a plate number in two boxes that overlap.
    Two pieces of digits only, closer than a quarter of their height, that
    make four to six digits together, are put back as one word. Numbers in
    neighbouring columns are a space apart and stay separate.
    """
    out = list(words)
    changed = True
    while changed:
        changed = False
        for i, a in enumerate(out):
            if not a.text.isdigit():
                continue
            height = max(1.0, a.y1 - a.y0)
            for j, b in enumerate(out):
                if j == i or not b.text.isdigit() or b.x0 < a.x0:
                    continue
                same_line = abs((a.y0 + a.y1) / 2 - (b.y0 + b.y1) / 2) <= height * 0.35
                gap = b.x0 - a.x1
                if same_line and gap <= height * 0.25 and 4 <= len(a.text) + len(b.text) <= 6:
                    joined = PaddleWord(a.text + b.text, a.x0, min(a.y0, b.y0), max(a.x1, b.x1), max(a.y1, b.y1), min(a.score, b.score))
                    out = [w for k, w in enumerate(out) if k not in (i, j)]
                    out.insert(min(i, j), joined)
                    changed = True
                    break
            if changed:
                break
    return out


def _join_dates(words: list[PaddleWord]) -> list[PaddleWord]:
    """
    "2028" "03" "- 23" on one line, side by side, is one date: 2028-03-23.

    The detector cuts a date at its dashes, and a dash is lost or stays on
    one of the pieces. Up to three pieces of digits (and dashes), close
    together in one row, whose digit groups are four, two and two (or two,
    two and four), are put back as one word.
    """
    original = {id(w): n for n, w in enumerate(words)}
    words = sorted(words, key=lambda w: ((w.y0 + w.y1) / 2, w.x0))
    used: set[int] = set()
    out: list[PaddleWord] = []
    rank: dict[int, int] = {}
    for i, first in enumerate(words):
        if i in used:
            continue
        if not _PIECE.fullmatch(first.text) or len(_groups(first.text)) >= 3:
            out.append(first)
            continue
        height = max(1.0, first.y1 - first.y0)
        row = [
            (j, w) for j, w in enumerate(words)
            if j not in used and j != i and _PIECE.fullmatch(w.text)
            and abs((w.y0 + w.y1) / 2 - (first.y0 + first.y1) / 2) <= height * 0.5
        ]
        chain = [(i, first)]
        while len(chain) < 3 and sum(len(_groups(w.text)) for _j, w in chain) < 3:
            last = chain[-1][1]
            taken = {c[0] for c in chain}
            nxt = min(
                (pair for pair in row if pair[0] not in taken and -height * 0.6 <= pair[1].x0 - last.x1 <= height * 1.6),
                key=lambda pair: pair[1].x0, default=None,
            )
            if nxt is None:
                break
            chain.append(nxt)
        groups = [g for _j, w in chain for g in _groups(w.text)]
        if len(chain) > 1 and [len(g) for g in groups] in _DATE_SHAPES:
            for j, _w in chain:
                used.add(j)
            ws = [w for _j, w in chain]
            joined = PaddleWord("-".join(groups), ws[0].x0, min(w.y0 for w in ws), ws[-1].x1, max(w.y1 for w in ws), min(w.score for w in ws))
            rank[id(joined)] = min(original[id(w)] for w in ws)
            out.append(joined)
            continue
        out.append(first)
    # Paddle's own order (lines top to bottom, words along each line) is kept.
    return sorted(out, key=lambda w: rank.get(id(w), original.get(id(w), 0)))


_AFTER_I = {
    "am", "have", "had", "was", "will", "would", "shall", "should", "can", "could", "may", "might", "must",
    "do", "did", "also", "therefore", "hereby", "took", "think", "believe", "hope", "ask", "request", "trust",
    "confirm", "look", "write", "wish", "want", "need", "remain", "agree", "understand", "note", "see",
}


def _english_i(words: list[PaddleWord]) -> list[PaddleWord]:
    """
    "1 am", "l have": the word I, read as a digit one or a small L.

    In a sans-serif type the capital I, the one and the small L are a bar
    each. A bar standing alone becomes I when a sentence starts there (the
    line's start, or after . ! ? :) and a lowercase word follows, or when
    the next word is one I usually comes before ("am", "have", "therefore").
    "Charter 1 provides" keeps its one.
    """
    rows: list[list[PaddleWord]] = []
    for word in sorted(words, key=lambda w: ((w.y0 + w.y1) / 2, w.x0)):
        middle = (word.y0 + word.y1) / 2
        if rows and abs(middle - (rows[-1][0].y0 + rows[-1][0].y1) / 2) <= (word.y1 - word.y0) * 0.45:
            rows[-1].append(word)
        else:
            rows.append([word])
    changed: dict[int, str] = {}
    for row in rows:
        row.sort(key=lambda w: w.x0)
        tokens = [(id(w), k, t) for w in row for k, t in enumerate(w.text.split(" "))]
        for n, (owner, k, token) in enumerate(tokens):
            # "1nternal", "1ndependent": a capital I read as a one at the
            # head of a lower-case word.
            if re.fullmatch(r"[1|]n[a-z]{3,}[.,;:]?", token):
                text = changed.get(owner, next(w.text for w in row if id(w) == owner))
                pieces = text.split(" ")
                pieces[k] = "I" + token[1:]
                changed[owner] = " ".join(pieces)
                continue
            if token not in ("1", "l", "|"):
                continue
            after = tokens[n + 1][2] if n + 1 < len(tokens) else ""
            before = tokens[n - 1][2] if n else ""
            if not after or not re.match(r"[a-z]", after) or _ARABIC.search(after):
                continue
            starts = not before or before[-1:] in ".!?:;"
            if starts or after.lower().strip(",.") in _AFTER_I:
                text = changed.get(owner, next(w.text for w in row if id(w) == owner))
                pieces = text.split(" ")
                pieces[k] = "I"
                changed[owner] = " ".join(pieces)
    if not changed:
        return words
    return [PaddleWord(changed[id(w)], w.x0, w.y0, w.x1, w.y1, w.score) if id(w) in changed else w for w in words]


def _lower_small_words(words: list[PaddleWord]) -> list[PaddleWord]:
    """
    "is" read "IS": a two-letter capital word set no taller than the small
    letters around it, between lower-case words, is lower case.
    """
    out = list(words)
    for index, word in enumerate(out):
        text = word.text.strip()
        if len(text) != 2 or not text.isalpha() or not text.isascii() or not text.isupper():
            continue
        tall = word.y1 - word.y0
        middle = (word.y0 + word.y1) / 2
        row = [w for w in out if w is not word and abs((w.y0 + w.y1) / 2 - middle) <= max(tall, w.y1 - w.y0) * 0.6]
        left = [w for w in row if w.x1 <= word.x0 + 2]
        right = [w for w in row if w.x0 >= word.x1 - 2]
        if not left or not right:
            continue
        before = max(left, key=lambda w: w.x1)
        after = min(right, key=lambda w: w.x0)
        if not (before.text.strip()[-1:].islower() and after.text.strip()[:1].islower()):
            continue
        if tall > 0.8 * min(before.y1 - before.y0, after.y1 - after.y0):
            continue
        out[index] = PaddleWord(text.lower(), word.x0, word.y0, word.x1, word.y1, word.score)
    return out


def _lone_characters(engine, png: bytes, words: list[PaddleWord]) -> list[PaddleWord]:
    """
    A word of one character ("I", "1", "&") standing alone on a line.

    The detector skips a box that thin, so "I have today replied" was read
    "have today replied". Ink on a text line that no word covers, the size
    of a letter or two, is read here by itself, with the recogniser only.
    """
    import cv2
    import numpy as np

    if not words:
        return []
    picture = cv2.imdecode(np.frombuffer(png, np.uint8), cv2.IMREAD_GRAYSCALE)
    if picture is None:
        return []
    _threshold, ink = cv2.threshold(picture, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    height_px, width_px = ink.shape
    lines: list[list[PaddleWord]] = []
    for word in sorted(words, key=lambda w: (w.y0 + w.y1) / 2):
        middle = (word.y0 + word.y1) / 2
        if lines and abs(middle - sum((w.y0 + w.y1) / 2 for w in lines[-1]) / len(lines[-1])) <= (word.y1 - word.y0) * 0.4:
            lines[-1].append(word)
        else:
            lines.append([word])
    found: list[PaddleWord] = []
    for line in lines:
        heights = sorted(w.y1 - w.y0 for w in line)
        tall = heights[len(heights) // 2]
        if tall < 8:
            continue
        top = int(max(0, sorted(w.y0 for w in line)[len(line) // 2]))
        bottom = int(min(height_px, sorted(w.y1 for w in line)[len(line) // 2]))
        left = int(max(0, min(w.x0 for w in line) - 2.5 * tall))
        right = int(min(width_px, max(w.x1 for w in line) + 2.5 * tall))
        band = ink[top:bottom, left:right].copy()
        if band.size == 0:
            continue
        for w in words:
            # Only words on this line: the padded boxes of the lines above and
            # below reach a few pixels into the band, and blanked whole columns.
            if min(w.y1, bottom) - max(w.y0, top) < 0.5 * (bottom - top):
                continue
            band[:, max(0, int(w.x0 - 3) - left): max(0, int(w.x1 + 3) - left)] = 0
        columns = band.max(axis=0) > 0
        x = 0
        while x < len(columns):
            if not columns[x]:
                x += 1
                continue
            start = x
            while x < len(columns) and columns[x]:
                x += 1
            # A small gap inside one letter (the bar of a "1") is the same piece.
            while x + 2 < len(columns) and columns[x + 1: x + 3].any():
                x += 1
                while x < len(columns) and columns[x]:
                    x += 1
            piece = band[:, start:x]
            rows = np.where(piece.max(axis=1) > 0)[0]
            wide = x - start
            if len(rows) == 0 or not (max(2.0, 0.05 * tall) <= wide <= 1.4 * tall) or (rows[-1] - rows[0]) < 0.45 * tall:
                continue
            x0, x1 = left + start, left + x
            text, score = _read_piece(engine, picture, line, x0, x1, top, bottom, tall)
            if not text or len(text) > 3 or score < 0.6:
                continue
            if not text.strip(".,'`’‘·:;-_"):
                continue  # a speck read as a stop: a lone stop between words is dust
            if x1 - x0 < 0.3 * tall:
                # A bar's box is as thin as its stroke; the letter's own
                # width keeps it from being taken for a speck later on.
                centre, half = (x0 + x1) / 2, 0.15 * tall
                x0, x1 = int(centre - half), int(centre + half + 1)
            found.append(PaddleWord(text, float(x0), float(top), float(x1), float(bottom), score * 100.0))
    return found


def _read_piece(engine, picture, line: list[PaddleWord], x0: int, x1: int, top: int, bottom: int, tall: float) -> tuple[str, float]:
    """
    One small piece of ink, read with the word beside it for context.

    A bar alone is "I", "1", "l" or "|" to the recogniser, at a low score.
    Read together with the next word ("I took"), the recogniser sees a line
    of text; the part before the known word is the piece.
    """
    import cv2

    height_px, width_px = picture.shape[:2]

    def recognise(a: int, b: int) -> tuple[str, float]:
        crop = picture[max(0, top - 4): min(height_px, bottom + 4), max(0, a): min(width_px, b)]
        if crop.size == 0:
            return "", 0.0
        result = engine(cv2.cvtColor(crop, cv2.COLOR_GRAY2BGR), use_det=False, use_cls=False, use_rec=True)
        texts = list(result.txts or ())
        scores = list(result.scores or ())
        if not texts or not scores:
            return "", 0.0
        return _logical(str(texts[0] or "")).strip(), float(scores[0])

    after = [w for w in line if w.x0 >= x1 - 1 and w.x0 - x1 <= tall * 1.2 and " " not in w.text.strip()]
    if after:
        nxt = min(after, key=lambda w: w.x0)
        text, score = recognise(x0 - 6, int(nxt.x1) + 4)
        known = nxt.text.strip()
        if known and text.endswith(known):
            piece = text[: -len(known)].strip()
            if piece and score >= 0.6:
                return piece, score
    before = [w for w in line if w.x1 <= x0 + 1 and x0 - w.x1 <= tall * 1.2 and " " not in w.text.strip()]
    if before:
        # The last piece on a line ("... compliance. I") is read with the
        # word before it instead.
        prev = max(before, key=lambda w: w.x1)
        text, score = recognise(int(prev.x0) - 4, x1 + 6)
        known = prev.text.strip()
        if known and text.startswith(known):
            piece = text[len(known):].strip()
            if piece and score >= 0.6:
                return piece, score
    return recognise(x0 - 6, x1 + 6)


def _cache_file(key: str) -> Path | None:
    try:
        from engine.paths import cache_dir

        folder = cache_dir() / "paddle"
        folder.mkdir(parents=True, exist_ok=True)
        return folder / f"{key}.json"
    except Exception:
        return None


def _cached(key: str) -> list[PaddleWord] | None:
    with _LOCK:
        if key in _MEMORY:
            return list(_MEMORY[key])
    path = _cache_file(key)
    if path is None or not path.is_file():
        return None
    try:
        words = [PaddleWord(*item) for item in json.loads(path.read_text(encoding="utf-8"))]
    except Exception:
        return None
    _remember(key, words)
    return list(words)


def _remember(key: str, words: list[PaddleWord]) -> None:
    with _LOCK:
        _MEMORY[key] = list(words)
        while len(_MEMORY) > 24:
            _MEMORY.pop(next(iter(_MEMORY)))


def _store(key: str, words: list[PaddleWord]) -> None:
    _remember(key, words)
    path = _cache_file(key)
    if path is None:
        return
    try:
        rows = [[w.text, w.x0, w.y0, w.x1, w.y1, w.score] for w in words]
        temp = path.with_suffix(f".{os.getpid()}.tmp")
        temp.write_text(json.dumps(rows, ensure_ascii=False), encoding="utf-8")
        os.replace(temp, path)
    except Exception:
        pass


def read(png: bytes, language: str = "ar") -> list[PaddleWord] | None:
    """
    Words on a page picture, in its pixels. None when Paddle is not there.

    The same picture is read once: the page reading, the column checks and
    the review all ask for it, from several processes, so the words are kept
    in memory and on disk by the picture's hash.
    """
    if not available():
        return None
    key = hashlib.sha1(png + b"|" + language[:2].lower().encode() + _MODEL_STAMP).hexdigest()
    hit = _cached(key)
    if hit is not None:
        return hit
    engine = _engine(language)
    if engine is None:
        return None
    try:
        result = engine(png, use_det=True, use_cls=False, use_rec=True)
    except Exception:
        return None
    words: list[PaddleWord] = []
    for box, text, score in zip(result.boxes if result.boxes is not None else [], result.txts or (), result.scores or ()):
        text = _logical(str(text or ""))
        if not text:
            continue
        xs = [float(point[0]) for point in box]
        ys = [float(point[1]) for point in box]
        words.append(PaddleWord(text, min(xs), min(ys), max(xs), max(ys), float(score) * 100.0))
    try:
        words += _lone_characters(engine, png, words)
    except Exception:
        pass
    words = _lower_small_words(_english_i(_join_number_pieces(_join_dates(words))))
    _store(key, words)
    return list(words)


# --------------------------------------------------------------------------
# One page in either script, with one detection pass.

_ARABIC_LETTER = re.compile("[؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿]")


def _arabic_letters(text: str) -> int:
    """Arabic letters, counted as the Word reader counts them."""
    try:
        from core.arabic_fixer import _arabic_count
    except Exception:
        return len(_ARABIC_LETTER.findall(text))
    return _arabic_count(text)


def _latin_word(text: str) -> bool:
    return len(re.findall(r"[A-Za-z]", text)) >= 3 and not _arabic_letters(text)


def _detect(engine, png: bytes):
    """The page picture, its word boxes and their crops, as the engine's own reading makes them."""
    engine.update_params(use_det=True, use_cls=False, use_rec=True)
    original = engine.load_img(png)
    image, record = engine.preprocess_img(original)
    crops, found = engine.detect_and_crop(image, record)
    return original, record, crops, found


def _recognise(engine, detected, indices: list[int] | None = None) -> list[tuple[int, PaddleWord]]:
    """
    The words in the chosen boxes, read by this engine's recogniser, each
    with the index of its box. The same steps as the engine's own call, so
    the words are the ones a full reading by this engine would give.
    """
    import copy

    from rapidocr.ch_ppocr_cls.utils import TextClsOutput

    original, record, crops, found = detected
    chosen = list(range(len(crops))) if indices is None else list(indices)
    if not chosen:
        return []
    boxes = copy.deepcopy(found)
    boxes.boxes = found.boxes[chosen]
    boxes.scores = [found.scores[i] for i in chosen]
    engine.update_params(use_det=True, use_cls=False, use_rec=True)
    texts = engine.recognize_txt([crops[i] for i in chosen])
    # Keep each word's box index through the engine's filtering.
    marks = list(texts.txts)
    result = engine.build_final_output(original, boxes, TextClsOutput(), texts, [crops[i] for i in chosen], copy.deepcopy(record))
    out: list[tuple[int, PaddleWord]] = []
    pool = [(index, text) for index, text in zip(chosen, marks) if str(text).strip()]
    used = 0
    for box, text, score in zip(result.boxes if getattr(result, "boxes", None) is not None else [], result.txts or (), result.scores or ()):
        while used < len(pool) and pool[used][1] != text:
            used += 1
        index = pool[used][0] if used < len(pool) else -1
        used += 1
        text = _logical(str(text or ""))
        if not text:
            continue
        xs = [float(point[0]) for point in box]
        ys = [float(point[1]) for point in box]
        out.append((index, PaddleWord(text, min(xs), min(ys), max(xs), max(ys), float(score) * 100.0)))
    return out


def _finish(engine, png: bytes, words: list[PaddleWord], lone: bool = True) -> list[PaddleWord]:
    if lone:
        try:
            words = words + _lone_characters(engine, png, words)
        except Exception:
            pass
    return _lower_small_words(_english_i(_join_number_pieces(_join_dates(words))))


def read_either(png: bytes) -> list[PaddleWord] | None:
    """
    The words of a page in Arabic, English or both, detected once.

    The same as reading with the Arabic model and, on a page that is mostly
    Latin, again with the English model, keeping the Arabic words of the
    first reading. The boxes are found once, and a sample of them tells the
    script first: an English page is read by the English model alone, and
    only the boxes it is unsure of are read by the Arabic one.
    """
    if not available():
        return None
    key = hashlib.sha1(png + b"|either" + _MODEL_STAMP).hexdigest()
    hit = _cached(key)
    if hit is not None:
        return hit
    arabic_engine = _engine("ar")
    english_engine = _engine("en")
    if arabic_engine is None:
        return None
    try:
        detected = _detect(arabic_engine, png)
    except Exception:
        # Nothing found on the page (the engine reports an empty detection).
        _store(key, [])
        return []
    count = len(detected[2])
    step = max(1, count // 40)
    sample = list(range(0, count, step))[:40]
    try:
        tried = _recognise(arabic_engine, detected, sample)
    except Exception:
        return None
    seen = [word for _index, word in tried]
    arabic = sum(1 for word in seen if _arabic_letters(word.text) >= 2)
    latin = sum(1 for word in seen if _latin_word(word.text))
    try:
        if english_engine is not None and latin >= max(5, arabic * 4):
            english = _recognise(english_engine, detected)
            # Arabic words come out of the English model as scraps it is
            # unsure of: only those boxes are read again in Arabic.
            sure = {index for index, word in english if word.score >= 90.0 and re.search(r"[A-Za-z0-9]", word.text)}
            again = [index for index in range(count) if index not in sure]
            found = _finish(english_engine, png, [word for _index, word in english])
            extra = [word for _index, word in _recognise(arabic_engine, detected, again)]
            found += [word for word in _finish(arabic_engine, png, extra, lone=False) if _arabic_letters(word.text) >= 3]
        else:
            # The sample is already read: only the other boxes are read now.
            done = set(sample)
            rest = _recognise(arabic_engine, detected, [index for index in range(count) if index not in done])
            words = [word for _index, word in sorted(tried + rest, key=lambda item: item[0])]
            found = _finish(arabic_engine, png, words)
            arabic = sum(1 for word in found if _arabic_letters(word.text) >= 2)
            latin = sum(1 for word in found if _latin_word(word.text))
            if english_engine is not None and latin >= max(5, arabic * 2):
                english = _finish(english_engine, png, [word for _index, word in _recognise(english_engine, detected)])
                if english:
                    found = english + [word for word in found if _arabic_letters(word.text) >= 3]
    except Exception:
        return None
    _store(key, found)
    return list(found)
