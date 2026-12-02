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
_MODEL_STAMP = b"v5-mobile-4"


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


def _logical(text: str) -> str:
    """The Arabic model writes a word from its left end: turn it round."""
    text = text.strip()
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
        result = engine(png)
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
    words = _join_number_pieces(_join_dates(words))
    _store(key, words)
    return list(words)
