# -*- coding: utf-8 -*-
"""
Arabic PDF workspace: Word and Excel in one local page.

The Word tab calls core.docx_converter.read_word_build, which keeps each page
so one page can be re-read without running the others again. The Excel tab calls
core.excel_converter.read_pdf_workbook, which keeps each row's page number.
The Excel tab can edit one page and re-scan that page, then writes a native
right-to-left sheet with a filled header, borders, and fitted columns.
Files are read and written on this computer.

Install once, from this folder:

    pip install -r requirements.txt

Start the app:

    streamlit run app.py

Streamlit prints a local address, usually http://localhost:8501
"""

from __future__ import annotations

import faulthandler as _faulthandler
import os as _os
import sys as _sys
from pathlib import Path as _Path


def _crash_log() -> None:
    """
    Keep the trace of a crash inside a library (PyMuPDF, Tesseract).

    Such a crash ends the app with no Python error: the browser just loses
    the page. The trace goes to crash.log next to the app (or in the app's
    data folder), so the cause can be found.
    """
    try:
        home = _os.environ.get("PDF_TOOL_HOME", "").strip()
        folder = _Path(home) if home else _Path(__file__).resolve().parent
        folder.mkdir(parents=True, exist_ok=True)
        handle = open(folder / "crash.log", "a", encoding="utf-8")
        _faulthandler.enable(file=handle, all_threads=True)
        _sys.modules[__name__].__dict__["_CRASH_HANDLE"] = handle
    except Exception:
        pass


if not _faulthandler.is_enabled():
    _crash_log()

import base64
import getpass
import hashlib
import html
import json
import os
import re
import sys
import threading
import time
from pathlib import Path

from excel_review import (
    audit_record,
    banner_facts,
    blank_text,
    classify_cells,
    clear_crop_library,
    clear_field_note,
    clip_acceptances,
    cluster_decision,
    cluster_review_items,
    crop_library_count,
    export_crop_library,
    load_review_session,
    progress_text,
    queue_status,
    read_print_date,
    remember_crop,
    save_review_session,
    suggestion_kind,
)
from page_images import card_png, cell_ink, cell_png, describe_pages, difficulty_score, ensure_page_bank
from io import BytesIO
from pathlib import Path

try:
    import streamlit as st
except ImportError:
    sys.stderr.write(
        "Install the libraries, then start the app:\n\n"
        "    pip install -r requirements.txt\n"
        "    streamlit run app.py\n"
    )
    raise SystemExit(1)

try:
    import pandas as pd
    from docx import Document

    from core.docx_converter import ConversionError as WordError
    from core.docx_converter import WordOptions
    from core.docx_converter import (
        read_word_build,
        write_word_build,
    )
    from core.pptx_converter import PptxError, convert_pdf_to_pptx
    from core.excel_converter import ConversionError as ExcelError
    from core.excel_converter import ExtractedTable
    from core.excel_converter import (
        delete_row_range,
        extract_page_tables,
        extract_row_band,
        fill_attributes_from_above,
        fill_blank_fields_from_above,
        merge_fragment_rows,
        read_pdf_workbook,
        load_cached_workbook,
        save_cached_workbook,
        validate_register,
        page_audit,
        normalize_edited_dates,
        repair_dates_in_range,
        replace_page_rows,
        replace_row_range,
        write_edited_excel,
        _coerce_excel_number,
        _export_column_kind,
        _nondata_kind,
        _protect_excel_date,
        _vehicle_field_at,
        suggest_cell,
        remember_correction,
        forget_correction,
        load_corrections,
        save_corrections,
        neighbourhood_make,
        crop_context_png,
        interpolate_row_y,
        vision_read_crop,
        partition_rows,
    )
    from utils.file_manager import conversion_workspace, read_output
except SystemExit as exc:
    _IMPORT_ERROR: BaseException | None = exc
except Exception as exc:
    _IMPORT_ERROR = exc
else:
    _IMPORT_ERROR = None


_WORD_RESULT = "word_result"
_WORD_TOKEN = "word_token"
_EXCEL_RESULT = "excel_result"
_EXCEL_TOKEN = "excel_token"

_WORD_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
_PPTX_RESULT = "pptx_result"
_PPTX_TOKEN = "pptx_token"
_PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
_EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

_ERROR_RULES = (
    ("password", "هذا الملف يطلب كلمة مرور. أدخل الكلمة الصحيحة ثم أعد التحويل."),
    ("no pages", "ملف PDF لا يحتوي على صفحات."),
    ("not a pdf", "الملف المرفوع ليس ملف PDF."),
    ("is empty", "ملف PDF فارغ."),
    ("no table was found on that page", "لم يُعثر على جدول في هذه الصفحة."),
    ("no table was found", "لم يُعثر على جدول أو فاتورة. يحتاج الملف إلى نص مرتب في صفوف وأعمدة."),
    ("page list has no numbers", "نطاق الصفحات فارغ."),
    ("page list", "تعذّر قراءة نطاق الصفحات. مثال: 1-5 أو 3,4,7."),
    ("is not in this pdf", "رقم الصفحة خارج ملف PDF."),
    ("is not in this document", "هذه الصفحة ليست ضمن الصفحات التي حُوّلت."),
    ("cover picture", "هذه الصفحة محفوظة كغلاف مصور. ألغِ الحفاظ على الصفحة الأولى ثم أعد التحويل إذا أردت تعديل نصها."),
    ("no re-scan to undo", "لا يوجد تعديل على هذه الصفحة للتراجع عنه."),
    ("did not produce any text", "لم ينتج عن هذه الصفحة نص يمكن إصلاحه."),
    ("could not be opened", "تعذّر فتح ملف PDF. قد يكون الملف تالفاً."),
    ("may be damaged", "تعذّر فتح ملف PDF. قد يكون الملف تالفاً."),
    ("could not be read", "تعذّر قراءة الملف."),
    ("close the excel", "أغلق ملف إكسل إن كان مفتوحاً، ثم أعد المحاولة."),
)


_CSS = """
<style>
:root {
  --ink: #23272E;
  --muted: #6B717B;
  --line: #D3D7DD;
  --card: #FFFFFF;
  --blue: #214B90;
  --blue-dark: #1A3C74;
  --red: #E3212E;
}
html, body, .stApp, [data-testid="stAppViewContainer"] {
  direction: rtl;
  color: var(--ink);
}
.stApp,
[data-testid="stMarkdownContainer"] p,
[data-testid="stMarkdownContainer"] li,
[data-testid="stWidgetLabel"] p,
.stApp button,
.stApp input,
.stApp textarea {
  font-family: "IBM Plex Sans Arabic", "Segoe UI", Tahoma, sans-serif;
}
.stApp [data-testid="stMarkdownContainer"] p,
.stApp [data-testid="stMarkdownContainer"] h1,
.stApp [data-testid="stMarkdownContainer"] h2,
.stApp [data-testid="stMarkdownContainer"] h3,
.stApp [data-testid="stMarkdownContainer"] li,
.stApp [data-testid="stWidgetLabel"] p {
  text-align: start !important;
}
.stApp button [data-testid="stMarkdownContainer"] p { text-align: center !important; }
[data-testid="stIconMaterial"] {
  font-family: "Material Symbols Rounded" !important;
  font-weight: 400 !important;
  font-style: normal !important;
  line-height: 1 !important;
  letter-spacing: normal !important;
  text-transform: none !important;
  white-space: nowrap !important;
  direction: ltr !important;
  width: 1.15rem !important;
  overflow: hidden !important;
}
[data-testid="stHeaderActionElements"] { display: none !important; }
.stApp {
  color-scheme: light;
  background: radial-gradient(ellipse at 50% 0, #F4F5F7 0, #DCDFE3 75%) fixed;
}
::selection { background: rgba(33, 75, 144, 0.18); }
[data-testid="stHeader"] { background: transparent; }
[data-testid="stDecoration"], footer, #MainMenu { display: none; }
[data-testid="stToolbar"] { visibility: hidden; height: 0; }
[data-testid="stMainBlockContainer"], .block-container {
  max-width: 1080px;
  padding-top: 1.2rem;
  padding-bottom: 2.4rem;
}

/* Header: the logo in the middle, the name under it, then the title. */
.brand { text-align: center; margin: 0 auto 1.2rem; }
.brand-mark {
  width: 76px; height: 76px; margin: 0 auto 0.4rem;
  background: #FFFFFF; border-radius: 18px;
  display: flex; align-items: center; justify-content: center;
  box-shadow: 0 4px 14px rgba(0, 0, 0, 0.12);
}
.brand-mark img { width: 58px; height: auto; }
.brand-name { font-size: 1.05rem; font-weight: 700; color: var(--ink); }
.brand-owner { font-size: 0.78rem; color: var(--muted); }
.stApp .brand h1 {
  margin: 0.9rem 0 0.2rem !important;
  padding: 0 !important;
  font-family: "IBM Plex Sans Arabic", "Segoe UI", Tahoma, sans-serif;
  font-size: 1.95rem !important;
  line-height: 1.4 !important;
  font-weight: 700;
  color: var(--ink);
  text-align: center !important;
}
.brand h1 em { font-style: normal; color: var(--blue); }
.stApp [data-testid="stMarkdownContainer"] p.brand-lead { margin: 0 !important; color: var(--muted); font-size: 0.98rem; text-align: center !important; }
.brand-rule { width: 60px; height: 3px; margin: 0.85rem auto 0; background: var(--red); border-radius: 2px; }

/* Language switch in the top corner. */
.st-key-lang { position: fixed; top: 14px; left: 24px; z-index: 1000001; width: auto !important; }
.st-key-lang button {
  border-radius: 999px;
  border: 1px solid var(--line);
  background: rgba(255, 255, 255, 0.7);
  min-height: 2.1rem;
  padding: 0.2rem 1rem;
}
.st-key-lang button p { font-size: 0.85rem; color: var(--muted); }

/* The working column. */
.st-key-home, .st-key-status { max-width: 760px; margin: 0 auto; }
.excel-hint { margin: 0 !important; color: var(--muted); font-size: 0.92rem; }

/* Drop zone. */
[data-testid="stFileUploaderDropzone"] {
  background: var(--card);
  border: 1.5px dashed #B5BCC6;
  border-radius: 20px;
  min-height: 7.5rem;
  flex-direction: column;
  justify-content: center;
  align-items: center;
  gap: 0.7rem;
  padding: 1.4rem;
}
[data-testid="stFileUploaderDropzoneInstructions"] { order: -1; }
[data-testid="stFileUploaderDropzone"] svg { color: var(--blue); }
[data-testid="stFileUploaderDropzoneInstructions"] { text-align: center; }
[data-testid="stFileUploaderDropzone"] > span > button {
  min-width: 9rem;
  min-height: 2.4rem;
  border-radius: 999px;
  border: 1px solid var(--line);
}
[data-testid="stFileUploaderDropzone"] > span > button p {
  font-size: 0 !important;
  line-height: 0 !important;
  color: transparent !important;
}
[data-testid="stFileUploaderDropzone"] > span > button p::after {
  content: "اختيار ملف";
  font-size: 0.92rem !important;
  line-height: 1.4 !important;
  font-weight: 700;
  color: var(--ink);
}
[data-testid="stFileUploaderDropzoneInstructions"] span {
  font-size: 0 !important;
  color: transparent !important;
}
[data-testid="stFileUploaderDropzoneInstructions"] span::after {
  content: "أفلت ملف PDF هنا";
  font-size: 1.05rem;
  line-height: 1.6;
  font-weight: 700;
  color: var(--ink);
}
[data-testid="stFileUploaderDropzoneInstructions"] small { display: none; }

/* Format cards: a radio drawn as three cards. */
.st-key-format { margin-top: 0.6rem; }
.st-key-format [data-testid="stElementContainer"], .st-key-format [data-testid="stRadio"] { width: 100% !important; }
.st-key-format [role="radiogroup"] { display: flex; flex-wrap: nowrap; gap: 0.9rem; width: 100%; }
.st-key-format [role="radiogroup"] > div { flex: 1 1 0; min-width: 0; }
.st-key-format [data-testid="stRadioOption"] {
  width: 100%;
  margin: 0;
  display: flex;
  flex-direction: column;
  align-items: flex-start;
  padding: 0.9rem 1.1rem;
  background: var(--card);
  border: 1px solid var(--line);
  border-radius: 16px;
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.05);
  cursor: pointer;
}
.st-key-format [data-testid="stRadioOption"] > div > div:first-child,
.st-key-mode [data-testid="stRadioOption"] > div > div:first-child { display: none; }
.st-key-format [data-testid="stRadioOption"]::before {
  width: 40px; height: 40px; margin-bottom: 0.55rem;
  border-radius: 11px; color: #FFFFFF;
  display: flex; align-items: center; justify-content: center;
  font: 800 17px "Segoe UI", Arial, sans-serif;
}
.st-key-format [data-testid="stRadioOption"] p { font-size: 1rem !important; font-weight: 700; color: var(--ink); margin: 0; }
.st-key-format [data-testid="stRadioOption"]::after { color: var(--muted); font-size: 0.82rem; margin-top: 0.1rem; }
.st-key-format [role="radiogroup"] > div[data-selected="true"] > [data-testid="stRadioOption"] {
  border: 1.5px solid var(--blue);
  box-shadow: 0 0 0 3px rgba(33, 75, 144, 0.14);
}

/* Mode pills, direction and the convert button on one line. */
.st-key-controls { margin-top: 0.4rem; }
.st-key-mode [role="radiogroup"] { gap: 0.5rem; flex-wrap: nowrap; }
.st-key-mode [data-testid="stRadioOption"] {
  margin: 0;
  padding: 0.45rem 1rem;
  border-radius: 999px;
  background: #ECEEF1;
  border: 1px solid var(--line);
  cursor: pointer;
}
.st-key-mode [data-testid="stRadioOption"] p { margin: 0; font-size: 0.9rem; color: #4A505A; white-space: nowrap; }
.st-key-mode [role="radiogroup"] > div[data-selected="true"] > [data-testid="stRadioOption"] { background: var(--ink); border-color: var(--ink); }
.st-key-mode [role="radiogroup"] > div[data-selected="true"] p { color: #FFFFFF; font-weight: 600; }
.st-key-controls [data-baseweb="select"] > div { border-radius: 999px; background: #ECEEF1; }
.stApp button[kind="primary"], [data-testid="stBaseButton-primary"] {
  background: var(--blue);
  border: 1px solid var(--blue);
  color: #FFFFFF;
  border-radius: 999px;
  font-weight: 700;
  min-height: 2.75rem;
  box-shadow: 0 6px 18px rgba(33, 75, 144, 0.3);
}
.stApp button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover {
  background: var(--blue-dark);
  border-color: var(--blue-dark);
  color: #FFFFFF;
}
.stApp button:disabled { opacity: 0.5; box-shadow: none; }
.st-key-home [data-testid="stExpander"] { margin-top: 0.6rem; background: rgba(255, 255, 255, 0.55); }

/* Results and review screens below. */
.section-label {
  margin: 0.85rem 0 0.4rem;
  font-size: 0.95rem;
  font-weight: 700;
  color: var(--ink);
}
.preview {
  background: var(--card);
  border: 1px solid var(--line);
  border-radius: 14px;
  padding: 0.85rem 1rem 0.45rem;
}
.preview h4 { margin: 0.15rem 0 0.35rem; font-size: 1.05rem; color: var(--ink); }
.preview p { margin: 0 0 0.55rem; color: #2F3540; line-height: 1.8; }
.stApp [data-testid="stMarkdownContainer"] p.foot { margin-top: 1.4rem; color: var(--muted); font-size: 0.8rem; text-align: center !important; }
[data-testid="stMetric"] {
  background: var(--card);
  border: 1px solid var(--line);
  border-radius: 14px;
  padding: 0.7rem 0.8rem;
}
[data-testid="stAlert"], [data-testid="stExpander"] { border-radius: 14px; }
[data-testid="stTextInput"] input { direction: ltr; text-align: left; }

@media (max-width: 720px) {
  .st-key-format [role="radiogroup"] { flex-wrap: wrap; }
  .brand h1 { font-size: 1.5rem !important; }
}
</style>
"""


# In the app window there is no browser around the page: Streamlit's own bar,
# its "running" figure and the page margin above the card are taken away.
_DESKTOP_CSS = """
<style>
[data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stStatusWidget"],
[data-testid="stDecoration"], [data-testid="stAppDeployButton"] { display: none !important; }
.block-container { padding-top: 1.4rem !important; }
</style>
"""


def _en() -> bool:
    """The page is shown in English (the language switch at the top)."""
    return st.session_state.get("ui_lang") == "en"


def _t(arabic: str, english: str) -> str:
    return english if _en() else arabic


def _arabic_error(exc: BaseException) -> str:
    text = str(exc).strip()
    lowered = text.lower()
    if _en():
        return f"Could not finish the conversion. {text}" if text else "Could not finish the conversion."
    for needle, message in _ERROR_RULES:
        if needle in lowered:
            return message
    if text:
        return f"تعذّر إكمال التحويل. {text}"
    return "تعذّر إكمال التحويل."


def _safe_stem(filename: str) -> str:
    stem = Path(filename or "document").stem
    cleaned = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', " ", stem)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned[:80] or "document"


def _size_label(num: int) -> str:
    if num < 1024:
        return f"{num} " + _t("بايت", "B")
    if num < 1024 * 1024:
        return f"{num / 1024:.0f} " + _t("ك.ب", "KB")
    return f"{num / (1024 * 1024):.1f} " + _t("م.ب", "MB")


def _require_pdf(data: bytes) -> None:
    if not data:
        raise ValueError("The PDF is empty.")
    if b"%PDF" not in data[:1024]:
        raise ValueError("That file is not a PDF.")


def _remember_upload(slot: str, uploaded) -> None:
    token = None
    if uploaded is not None:
        identity = getattr(uploaded, "file_id", None) or uploaded.name
        token = f"{identity}:{uploaded.size}"
    token_key = {"word": _WORD_TOKEN, "pptx": _PPTX_TOKEN}.get(slot, _EXCEL_TOKEN)
    result_key = {"word": _WORD_RESULT, "pptx": _PPTX_RESULT}.get(slot, _EXCEL_RESULT)
    if st.session_state.get(token_key) != token:
        st.session_state[token_key] = token
        st.session_state.pop(result_key, None)


def _convert_word(data: bytes, filename: str, password: str, options: WordOptions):
    _require_pdf(data)
    stem = _safe_stem(filename)
    with conversion_workspace("pdf-word-") as root:
        source = root / f"{stem}.pdf"
        target = root / f"{stem}.docx"
        source.write_bytes(data)
        build = read_word_build(source, password or "", options)
        counts = write_word_build(build, target)
        return read_output(target), counts, build


def _convert_excel(data: bytes, filename: str, password: str, progress, strict: bool = True, direction: str = "auto") -> dict:
    """Read every page once and keep each row tagged with that page number."""
    _require_pdf(data)
    opened = time.perf_counter()
    cached = load_cached_workbook(data, password or "", bool(strict), direction or "auto")
    if cached:
        cached["pdf"] = data
        cached["password"] = password or ""
        cached["direction"] = direction or "auto"
        cached["print_date"] = read_print_date(data, password or "")
        cached["revision"] = 0
        cached["built_revision"] = 0
        cached["dirty"] = False
        cached["review_cursor"] = 0
        cached["review_open"] = False
        cached["timings"] = [{"name": "cache", "seconds": round(time.perf_counter() - opened, 3)}]
        if not cached.get("page_kinds"):
            cached["page_kinds"] = describe_pages(data)
        ensure_page_bank(data)
        return cached
    stem = _safe_stem(filename)
    with conversion_workspace("pdf-excel-") as root:
        source = root / f"{stem}.pdf"
        source.write_bytes(data)
        state = read_pdf_workbook(source, password or "", progress=progress, strict=bool(strict))
        target = root / f"{stem}.xlsx"
        write_started = time.perf_counter()
        if state["rows"] or state["figures"]:
            write_edited_excel(
                state["columns"],
                state["rows"],
                state["page_numbers"],
                target,
                state.get("kind") or "",
                state.get("figures"),
                strict=bool(strict),
                validation=state.get("validation"),
                direction=direction or "auto",
                provenance=state.get("provenance"),
                suggestions=state.get("suggestions"),
                raw_readings=state.get("raw_readings"),
            )
            payload = read_output(target)
        else:
            payload = b""
        write_seconds = round(time.perf_counter() - write_started, 3)
    state["bytes"] = payload
    timings = list(state.get("timings") or [])
    timings.append({"name": "build_excel", "seconds": write_seconds})
    state["timings"] = timings
    save_cached_workbook(data, password or "", bool(strict), direction or "auto", state)
    state["pdf"] = data
    state["password"] = password or ""
    state["direction"] = direction or "auto"
    state["print_date"] = read_print_date(data, password or "")
    state["revision"] = 0
    state["built_revision"] = 0
    state["review_cursor"] = 0
    state["review_open"] = False
    state["page_kinds"] = describe_pages(data)
    ensure_page_bank(data)
    return state


def _clip(text: str, limit: int = 320) -> str:
    compact = " ".join(text.split())
    if len(compact) <= limit:
        return compact
    return compact[: limit - 1].rstrip() + "…"


def _fail(status, exc: BaseException, unexpected: bool = False) -> None:
    status.update(label=_t("تعذّر التحويل", "Conversion failed"), state="error", expanded=True)
    if unexpected:
        st.error(_t("حدث خطأ غير متوقع أثناء التحويل.", "Something unexpected went wrong during the conversion."))
        st.exception(exc)
        return
    st.error(_arabic_error(exc))


def _run_word(uploaded, password: str, options: WordOptions, verify: bool = False) -> None:
    with st.status(_t("جارٍ استخراج النص والفقرات...", "Reading the text and paragraphs..."), expanded=False) as status:
        try:
            payload, counts, build = _convert_word(uploaded.getvalue(), uploaded.name, password, options)
        except (WordError, ValueError) as exc:
            _fail(status, exc)
            return
        except Exception as exc:
            _fail(status, exc, unexpected=True)
            return
        status.update(label=_t("اكتمل استخراج النص", "Text read"), state="complete")
    st.session_state[_WORD_RESULT] = {
        "bytes": payload,
        "name": f"{_safe_stem(uploaded.name)}.docx",
        "counts": counts,
        "build": build,
        "pdf": uploaded.getvalue(),
        "password": password or "",
        "revision": 0,
        "options": options,
        "filename": uploaded.name,
    }
    if verify:
        st.session_state[_WORD_RESULT]["verify"] = _verify_word(uploaded.getvalue(), password or "", build)
        _auto_fix(st.session_state[_WORD_RESULT])
    st.toast(_t("تم إنشاء ملف وورد", "Word file ready"))


def _verify_word(pdf_bytes: bytes, password: str, build) -> dict | None:
    """Read each page from its picture and hold its words and numbers against the Word text."""
    try:
        import fitz

        from core import text_verify
    except Exception:
        return None
    if not text_verify.available():
        return {"unavailable": True}
    bar = st.progress(0.0, text=_t("جارٍ التحقق من النص بقراءة صور الصفحات…", "Checking the text against the page pictures…"))

    def progress(done: int, total: int) -> None:
        bar.progress(done / max(1, total), text=_t(f"التحقق من النص: صفحة {done} من {total}", f"Checking the text: page {done} of {total}"))

    try:
        from core.pdf_loader import upright_pages

        document = fitz.open(stream=pdf_bytes, filetype="pdf")
        if document.needs_pass:
            document.authenticate(password)
        upright_pages(document)
        verdicts = text_verify.verify_build(document, build, progress=progress)
        document.close()
    except Exception as exc:
        bar.empty()
        return {"error": str(exc)}
    bar.empty()
    return {"summary": text_verify.summary(verdicts), "verdicts": verdicts}


def _auto_fix(result: dict) -> None:
    """
    Mend what the text check found, where the page picture settles it.

    A page whose text does not match its picture is read again from the
    picture, and kept only when it then agrees better. A turned-around
    number, or a word the picture shows for sure (read twice alike), is
    changed in the Word file. Every change is listed for a glance.
    """
    check = result.get("verify") or {}
    summary = check.get("summary")
    if not summary:
        return
    weak = [page for page in summary.get("weak_pages") or [] if page not in (result.get("picture_pages") or [])]
    if weak and result.get("options") is not None:
        before = {key: result.get(key) for key in ("bytes", "counts", "build", "options", "verify", "picture_pages", "revision")}
        _reread_from_picture(result, weak)
        after = (result.get("verify") or {}).get("summary")
        if not after or after.get("rate", 0.0) < summary.get("rate", 0.0):
            result.update(before)  # the picture reading was no better
        else:
            result["auto_reread"] = weak
    check = result.get("verify") or {}
    verdicts = check.get("verdicts")
    if not verdicts:
        return
    try:
        import fitz

        from core import auto_fix, text_verify
        from core.pdf_loader import upright_pages

        document = fitz.open(stream=result["pdf"], filetype="pdf")
        if document.needs_pass:
            document.authenticate(result.get("password") or "")
        upright_pages(document)
        build = result["build"]
        everything = "\n".join(text_verify.page_text(record, build.chrome) for record in build.pages)
        with st.spinner(_t("جارٍ تصحيح ما تحسمه صورة الصفحة…", "Fixing what the page picture settles…")):
            fixes = auto_fix.plan(document, verdicts, everything)
            payload, done = auto_fix.apply(result["bytes"], fixes)
        document.close()
    except Exception:
        return
    if done:
        auto_fix.settled(verdicts, done)
        result["bytes"] = payload
        result["fixes"] = done
        check["summary"] = text_verify.summary(verdicts)


def _reread_from_picture(result: dict, pages: list[int]) -> None:
    """Convert again, reading the given pages from their picture (OCR) instead of their text."""
    import dataclasses

    options = dataclasses.replace(
        result["options"],
        picture_pages=tuple(sorted(set(result["options"].picture_pages or ()) | set(pages))),
    )
    with st.spinner(_t("جارٍ قراءة الصفحات من صورتها…", "Reading the pages from their picture…")):
        try:
            payload, counts, build = _convert_word(result["pdf"], result.get("filename") or result["name"], result.get("password") or "", options)
        except Exception as exc:
            st.error(_t("تعذّرت إعادة القراءة: ", "Reading again failed: ") + _clip(str(exc)))
            return
    result.update({"bytes": payload, "counts": counts, "build": build, "options": options})
    result.pop("fixes", None)
    result["revision"] = int(result.get("revision") or 0) + 1
    result["verify"] = _verify_word(result["pdf"], result.get("password") or "", build)
    result["picture_pages"] = list(options.picture_pages)


def _verify_crop(pdf_bytes: bytes, password: str, page: int, box: tuple) -> bytes | None:
    """The spot on the PDF page where a word was seen, with a little room around it."""
    try:
        import fitz

        from core.pdf_loader import upright_pages

        document = fitz.open(stream=pdf_bytes, filetype="pdf")
        if document.needs_pass:
            document.authenticate(password)
        upright_pages(document)
        sheet = document[page - 1]
        rect = fitz.Rect(box)
        clip = fitz.Rect(rect.x0 - 60, rect.y0 - 6, rect.x1 + 60, rect.y1 + 6) & sheet.rect
        # Mark the word itself.
        sheet.draw_rect(rect + (-1.5, -1.5, 1.5, 1.5), color=(0.9, 0.1, 0.1), width=1.2, overlay=True)
        shot = sheet.get_pixmap(dpi=170, clip=clip)
        data = shot.tobytes("png")
        document.close()
        return data
    except Exception:
        return None


def _show_verify(result: dict) -> None:
    check = result.get("verify")
    if not check:
        return
    st.markdown(f'<div class="section-label">{_t("التحقق من النص", "Text check")}</div>', unsafe_allow_html=True)
    if check.get("unavailable"):
        st.caption(_t("التحقق بالصورة غير متاح على هذا الجهاز (نماذج التعرف الضوئي غير موجودة).", "The picture check is not available on this computer (the OCR models are missing)."))
        return
    if check.get("error"):
        st.caption(_t("تعذّر التحقق من النص: ", "The text check failed: ") + _clip(check["error"]))
        return
    summary = check["summary"]
    _show_fixes(result)
    if result.get("picture_pages"):
        pages = ", ".join(str(item) for item in result["picture_pages"])
        st.info(_t(
            f"الصفحات ({pages}) قُرئت من صورتها بالتعرف الضوئي لأن نصها في الـ PDF تالف. راجعها بسرعة، فالقراءة الضوئية قد تخطئ في حرف نادراً.",
            f"Pages ({pages}) were read from their picture with OCR, because their PDF text is broken. Skim them: OCR can rarely miss a letter.",
        ))
    if not summary["checked"]:
        if result.get("picture_pages"):
            return
        st.caption(_t("لا يوجد نص يمكن التحقق منه في هذا الملف (صفحات مصوّرة قُرئت بالتعرف الضوئي).", "No text to check (scanned pages were already read with OCR)."))
        return
    numbers = summary["numbers"]
    words = summary["words"]
    weak = summary["weak_pages"]
    rate = summary["rate"]
    if weak:
        pages = "، ".join(str(item) for item in weak) if not _en() else ", ".join(str(item) for item in weak)
        st.error(_t(
            f"نص الصفحات ({pages}) لا يطابق ما تُظهره صورتها. قد يكون خط الـ PDF تالفاً. لا تعتمد على هذه الصفحات قبل مراجعتها.",
            f"The text of pages ({pages}) does not match their picture; the PDF's font may be broken. Review these pages before relying on them.",
        ))
        if result.get("options") is not None and st.button(
            _t(f"أعد قراءة الصفحات ({pages}) من صورتها", f"Read pages ({pages}) again from their picture"),
            key=f"verify_reread_{result.get('revision', 0)}",
            type="primary",
            icon=":material/document_scanner:",
        ):
            _reread_from_picture(result, weak)
            _auto_fix(result)
            st.rerun()
    if numbers:
        st.error(_t(f"أرقام تختلف عن الأصل ({len(numbers)}): راجعها قبل الاعتماد على الملف.", f"Numbers that differ from the original ({len(numbers)}): review them before relying on the file."))
        _verify_items(result, numbers)
    if not weak and not numbers:
        st.success(_t(
            f"تمت مقارنة {summary['checked']} كلمة ورقم مع صور الصفحات: {rate:.0%} متطابقة، وكل الأرقام مطابقة للأصل.",
            f"{summary['checked']} words and numbers compared with the page pictures: {rate:.0%} agree, and every number matches the original.",
        ))
    else:
        st.caption(_t(f"نسبة التطابق مع صور الصفحات: {rate:.0%} من {summary['checked']} كلمة.", f"Agreement with the page pictures: {rate:.0%} of {summary['checked']} words."))
    if words:
        with st.expander(_t(f"كلمات للمراجعة ({len(words)}) — قد يكون بعضها خطأ في القراءة الضوئية نفسها", f"Words to review ({len(words)}) — some may be OCR's own misreading"), expanded=not weak and len(words) <= 8):
            _verify_items(result, words)


def _show_fixes(result: dict) -> None:
    """What the converter mended by itself, each with its spot on the page."""
    reread = result.get("auto_reread") or []
    if reread:
        pages = "، ".join(str(item) for item in reread) if not _en() else ", ".join(str(item) for item in reread)
        st.success(_t(
            f"نص الصفحات ({pages}) لم يطابق صورتها، فأُعيدت قراءتها من الصورة تلقائياً وصارت أقرب للأصل.",
            f"The text of pages ({pages}) did not match their picture; they were read again from the picture automatically and now match it better.",
        ))
    fixes = result.get("fixes") or []
    if not fixes:
        return
    st.success(_t(
        f"صُحّح {len(fixes)} خطأ تلقائياً، بعد التأكد منه بقراءة الصورة مرتين. القائمة أدناه للاطلاع.",
        f"{len(fixes)} mistakes were fixed automatically, each confirmed by reading the picture twice. The list is below for a glance.",
    ))
    with st.expander(_t(f"التصحيحات التلقائية ({len(fixes)})", f"Automatic fixes ({len(fixes)})"), expanded=False):
        for fix in fixes[:60]:
            left, right = st.columns([3, 2])
            with left:
                image = _verify_crop(result.get("pdf") or b"", result.get("password") or "", fix.page, fix.box)
                if image:
                    st.image(image, width="stretch")
            with right:
                label = _t("رقم مقلوب", "Reversed number") if fix.kind == "number" else _t("كلمة", "Word")
                st.markdown(
                    f"**{label}** · {_t('صفحة', 'page')} {fix.page}  \n"
                    f"{_t('كان', 'Was')}: `{fix.before}`  \n"
                    f"{_t('صار', 'Now')}: `{fix.after}`"
                )
        if len(fixes) > 60:
            st.caption(_t(f"و{len(fixes) - 60} غيرها.", f"And {len(fixes) - 60} more."))


def _verify_items(result: dict, items: list, limit: int = 40) -> None:
    for item in items[:limit]:
        left, right = st.columns([3, 2])
        with left:
            image = _verify_crop(result.get("pdf") or b"", result.get("password") or "", item.page, item.box)
            if image:
                st.image(image, width="stretch")
        with right:
            label = {
                "reversed_number": _t("رقم مقلوب", "Reversed number"),
                "number": _t("رقم مختلف", "Different number"),
            }.get(item.kind, _t("كلمة مختلفة", "Different word"))
            st.markdown(
                f"**{label}** · {_t('صفحة', 'page')} {item.page}  \n"
                f"{_t('في الصورة', 'On the page')}: `{item.seen}`  \n"
                f"{_t('في الوورد', 'In Word')}: `{item.written or '—'}`"
            )
    if len(items) > limit:
        st.caption(_t(f"و{len(items) - limit} غيرها.", f"And {len(items) - limit} more."))


def _word_render_pdf(docx_bytes: bytes) -> tuple[bytes | None, str]:
    """
    The Word file printed to PDF, as Word itself lays it out (LibreOffice
    where Word is not installed). Cached per file, so moving between pages
    does not print it again.
    """
    key = hashlib.sha1(docx_bytes).hexdigest()
    cached = st.session_state.get("_word_preview_pdf")
    if cached and cached.get("key") == key:
        return cached.get("pdf"), cached.get("renderer", "")
    from core.visual_check import RenderError, available_renderers, render_docx

    if not available_renderers():
        st.session_state["_word_preview_pdf"] = {"key": key, "pdf": None, "renderer": ""}
        return None, ""
    with conversion_workspace("pdf-word-preview-") as root:
        source = root / "preview.docx"
        target = root / "preview.pdf"
        source.write_bytes(docx_bytes)
        try:
            renderer = render_docx(source, target)
            data = target.read_bytes()
        except (RenderError, OSError) as exc:
            st.caption(_t("تعذّر تجهيز المعاينة: ", "Could not prepare the preview: ") + str(exc))
            return None, ""
    st.session_state["_word_preview_pdf"] = {"key": key, "pdf": data, "renderer": renderer}
    return data, renderer


@st.cache_data(show_spinner=False, max_entries=64)
def _page_png(pdf_bytes: bytes, page: int, width_px: int = 900) -> bytes | None:
    import fitz

    with fitz.open(stream=pdf_bytes, filetype="pdf") as document:
        if page < 1 or page > document.page_count:
            return None
        leaf = document[page - 1]
        zoom = width_px / max(1.0, float(leaf.rect.width))
        return leaf.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False).tobytes("png")


def _page_count(pdf_bytes: bytes) -> int:
    import fitz

    with fitz.open(stream=pdf_bytes, filetype="pdf") as document:
        return document.page_count


def _word_visual_preview(result: dict) -> None:
    """Each Word page as Word shows it, beside the PDF page, before the download."""
    docx_bytes = result.get("bytes")
    pdf_bytes = result.get("pdf")
    if not docx_bytes:
        return
    st.markdown(f'<div class="section-label">{_t("معاينة قبل التنزيل", "Preview before download")}</div>', unsafe_allow_html=True)
    with st.spinner(_t("جارٍ تجهيز المعاينة…", "Preparing the preview…")):
        printed, renderer = _word_render_pdf(docx_bytes)
    if not printed:
        st.caption(_t("المعاينة تحتاج Microsoft Word أو LibreOffice على هذا الجهاز.", "The preview needs Microsoft Word or LibreOffice on this computer."))
        return
    word_pages = _page_count(printed)
    pdf_pages = _page_count(pdf_bytes) if pdf_bytes else 0
    if word_pages < 1:
        return
    token = st.session_state.get(_WORD_TOKEN) or "word"
    key = f"word_preview_page_{token}"
    current = int(st.session_state.get(key, 1))
    current = min(max(current, 1), word_pages)
    back, label, forward = st.columns([1, 3, 1])
    with back:
        if st.button(_t("السابقة", "Previous"), key=f"{key}_back", width="stretch", disabled=current <= 1):
            current -= 1
    with forward:
        if st.button(_t("التالية", "Next"), key=f"{key}_next", width="stretch", disabled=current >= word_pages):
            current += 1
    with label:
        current = st.select_slider(
            "صفحة",
            options=list(range(1, word_pages + 1)),
            value=current,
            key=f"{key}_slider_{current}",
            label_visibility="collapsed",
            format_func=lambda number: _t(f"صفحة {number} من {word_pages}", f"Page {number} of {word_pages}"),
        )
    st.session_state[key] = current
    view = st.segmented_control(
        "طريقة العرض",
        options=["side", "word"],
        format_func=lambda item: _t("بجانب الأصل", "Side by side") if item == "side" else _t("الوورد بحجم كبير", "Word, large"),
        default="side",
        key=f"{key}_view",
        label_visibility="collapsed",
    )
    word_caption = _t("ملف الوورد", "Word file") + (
        _t(" (كما يعرضه Word)", " (as Word shows it)") if renderer == "word" else _t(" (عرض LibreOffice)", " (LibreOffice view)")
    )
    if view == "word":
        st.caption(word_caption)
        image = _page_png(printed, current, 1400)
        if image:
            st.image(image, width="stretch")
    else:
        left, right = st.columns(2)
        with right:
            st.caption(word_caption)
            image = _page_png(printed, current)
            if image:
                st.image(image, width="stretch")
        with left:
            st.caption(_t("الأصل PDF", "Original PDF"))
            if pdf_bytes and current <= pdf_pages:
                image = _page_png(pdf_bytes, current)
                if image:
                    st.image(image, width="stretch")
            elif pdf_bytes:
                st.caption(_t("ملف الوورد أطول من الـ PDF بصفحة أو أكثر.", "The Word file is longer than the PDF."))
    if pdf_pages and word_pages != pdf_pages:
        st.caption(_t(f"الـ PDF {pdf_pages} صفحة، والوورد {word_pages} صفحة.", f"The PDF has {pdf_pages} pages, the Word file {word_pages}."))


def _show_word_result() -> None:
    result = st.session_state.get(_WORD_RESULT)
    if not result:
        return
    counts = result["counts"]
    skipped = list(counts.get("skipped") or [])
    st.success(_t("المستند جاهز للتنزيل.", "The document is ready to download."), title=_t("تم إنشاء ملف وورد", "Word file created"))
    if skipped:
        st.warning(_t("بقيت بعض الصفحات خارج المستند:", "Some pages were left out of the document:") + "\n\n" + "\n".join(f"• {item}" for item in skipped))
    retries = list(counts.get("retries") or [])
    if retries:
        # The reader's own notes (which reader took each page, tables found):
        # useful when a page looks wrong, noise otherwise.
        with st.expander(_t("تفاصيل تقنية عن القراءة", "Technical reading details"), expanded=False):
            st.caption("\n\n".join(f"• {item}" for item in retries))
    review = list(counts.get("review") or [])
    # A page read from its picture is not held against its broken text layer.
    from_picture = {f"Page {number}:" for number in result.get("picture_pages") or []}
    review = [item for item in review if not any(item.startswith(prefix) for prefix in from_picture)]
    if review:
        # Pages whose words the converter could not all match with the PDF.
        lines = []
        for item in review:
            if not _en():
                item = item.replace("Page ", "صفحة ").replace(" of its words found", " من كلماتها وُجدت").replace("check:", "راجع:")
            lines.append(f"• {item}")
        st.warning(_t("صفحات يُستحسن مراجعتها (قد تكون فيها كلمات غير دقيقة):", "Pages worth checking (some words may be wrong):") + "\n\n" + "\n".join(lines))
    _show_verify(result)
    _word_visual_preview(result)
    st.download_button(
        _t("تنزيل ملف وورد", "Download Word file"),
        data=result["bytes"],
        file_name=result["name"],
        mime=_WORD_MIME,
        type="primary",
        width="stretch",
        key="word_download",
        icon=":material/download:",
        icon_position="right",
    )


def _convert_pptx(data: bytes, filename: str, password: str, mode: str, pages: str, progress=None):
    _require_pdf(data)
    stem = _safe_stem(filename)
    with conversion_workspace("pdf-pptx-") as root:
        source = root / f"{stem}.pdf"
        target = root / f"{stem}.pptx"
        source.write_bytes(data)
        result = convert_pdf_to_pptx(source, target, password or "", mode=mode, pages=pages, progress=progress)
        return read_output(target), result


def _run_pptx(uploaded, password: str, mode: str, pages: str) -> None:
    with st.status(_t("جارٍ إنشاء الشرائح...", "Building the slides..."), expanded=False) as status:
        bar = st.progress(0.0)

        def progress(done: int, total: int) -> None:
            bar.progress(min(1.0, done / max(total, 1)), text=_t(f"صفحة {done} من {total}", f"Page {done} of {total}"))

        try:
            payload, result = _convert_pptx(uploaded.getvalue(), uploaded.name, password, mode, pages, progress)
        except (PptxError, ValueError) as exc:
            _fail(status, exc)
            return
        except Exception as exc:
            _fail(status, exc, unexpected=True)
            return
        status.update(label=_t("اكتملت الشرائح", "Slides ready"), state="complete")
    st.session_state[_PPTX_RESULT] = {
        "bytes": payload,
        "name": f"{_safe_stem(uploaded.name)}.pptx",
        "result": result,
        "pdf": uploaded.getvalue(),
        "pages": pages,
    }
    st.toast(_t("تم إنشاء ملف باوربوينت", "PowerPoint file ready"))


def _pptx_render_pdf(pptx_bytes: bytes) -> bytes | None:
    """The slides printed to PDF by LibreOffice, cached per file, for the preview."""
    key = hashlib.sha1(pptx_bytes).hexdigest()
    cached = st.session_state.get("_pptx_preview_pdf")
    if cached and cached.get("key") == key:
        return cached.get("pdf")
    from core.visual_check import RenderError, render_slides

    data = None
    with conversion_workspace("pdf-pptx-preview-") as root:
        source = root / "preview.pptx"
        target = root / "preview.pdf"
        source.write_bytes(pptx_bytes)
        try:
            render_slides(source, target)
            data = target.read_bytes()
        except (RenderError, OSError):
            data = None
    st.session_state["_pptx_preview_pdf"] = {"key": key, "pdf": data}
    return data


def _pptx_visual_preview(record: dict) -> None:
    pptx_bytes = record.get("bytes")
    pdf_bytes = record.get("pdf")
    if not pptx_bytes:
        return
    st.markdown(f'<div class="section-label">{_t("معاينة قبل التنزيل", "Preview before download")}</div>', unsafe_allow_html=True)
    with st.spinner(_t("جارٍ تجهيز المعاينة…", "Preparing the preview…")):
        printed = _pptx_render_pdf(pptx_bytes)
    if not printed:
        st.caption(_t("المعاينة تحتاج LibreOffice على هذا الجهاز. الملف نفسه جاهز للتنزيل.", "The preview needs LibreOffice on this computer. The file itself is ready."))
        return
    slides = _page_count(printed)
    if slides < 1:
        return
    chosen: list[int] = []
    if pdf_bytes:
        try:
            from core.pptx_converter import parse_pages

            chosen = parse_pages(record.get("pages") or "", _page_count(pdf_bytes))
        except Exception:
            chosen = []
    token = st.session_state.get(_PPTX_TOKEN) or "pptx"
    key = f"pptx_preview_{token}"
    current = min(max(int(st.session_state.get(key, 1)), 1), slides)
    if slides > 1:
        current = st.select_slider(
            "شريحة",
            options=list(range(1, slides + 1)),
            value=current,
            key=f"{key}_slider",
            label_visibility="collapsed",
            format_func=lambda number: _t(f"شريحة {number} من {slides}", f"Slide {number} of {slides}"),
        )
    st.session_state[key] = current
    left, right = st.columns(2)
    with right:
        st.caption(_t("الشريحة (عرض LibreOffice)", "Slide (LibreOffice view)"))
        image = _page_png(printed, current)
        if image:
            st.image(image, width="stretch")
    with left:
        st.caption(_t("الأصل PDF", "Original PDF"))
        if pdf_bytes and current - 1 < len(chosen):
            image = _page_png(pdf_bytes, chosen[current - 1] + 1)
            if image:
                st.image(image, width="stretch")


def _show_pptx_result() -> None:
    record = st.session_state.get(_PPTX_RESULT)
    if not record:
        return
    result = record["result"]
    st.success(_t("العرض جاهز للتنزيل.", "The presentation is ready to download."), title=_t("تم إنشاء ملف باوربوينت", "PowerPoint file created"))
    remarks = []
    if result.rebuilt:
        remarks.append(_t(f"{result.rebuilt} صفحة ممسوحة أُعيد بناؤها بتنسيقها.", f"{result.rebuilt} scanned pages rebuilt with their layout."))
    if result.scanned:
        remarks.append(_t(f"{result.scanned} صفحة ممسوحة قُرئت كلماتها من الصورة.", f"{result.scanned} scanned pages read from the image."))
    if result.picture_slides and record.get("result") and result.picture_slides < result.slides:
        remarks.append(_t(f"{result.picture_slides} صفحة بقيت صورة لأن نصها لا يمكن فصله عن الرسم.", f"{result.picture_slides} pages stayed pictures: their text cannot be separated from the drawing."))
    if remarks:
        st.info("\n\n".join(remarks))
    if result.notes:
        with st.expander(_t("تفاصيل تقنية عن القراءة", "Technical reading details"), expanded=False):
            st.caption("\n\n".join(f"• {item}" for item in result.notes[:80]))
    _pptx_visual_preview(record)
    st.download_button(
        _t("تنزيل ملف باوربوينت", "Download PowerPoint file"),
        data=record["bytes"],
        file_name=record["name"],
        mime=_PPTX_MIME,
        type="primary",
        width="stretch",
        key="pptx_download",
        icon=":material/download:",
        icon_position="right",
    )


def _run_excel(uploaded, password: str, strict: bool = True, direction: str = "auto") -> None:
    with st.status(_t("جارٍ قراءة الجداول...", "Reading the tables..."), expanded=True) as status:
        bar = st.progress(0.0, text=_t("بدء القراءة", "Starting"))

        def report(message: str) -> None:
            match = re.search(r"Reading page (\d+) of (\d+)", message or "")
            eta = re.search(r"ETA (\d+)", message or "")
            if match:
                done = int(match.group(1))
                total = max(int(match.group(2)), 1)
                text = _t(f"قراءة الصفحة {done} من {total}", f"Reading page {done} of {total}")
                if eta:
                    text += _t(f" — المتبقي حوالي {eta.group(1)} ث", f" — about {eta.group(1)} s left")
                bar.progress(min(done / total, 1.0), text=text)
                status.write(text)
            elif message:
                status.write(message)

        started = time.perf_counter()
        try:
            state = _convert_excel(uploaded.getvalue(), uploaded.name, password, report, strict, direction)
            state["elapsed"] = round(time.perf_counter() - started, 1)
        except (ExcelError, ValueError) as exc:
            _fail(status, exc)
            return
        except Exception as exc:
            _fail(status, exc, unexpected=True)
            return
        status.update(label=_t("اكتمل استخراج الجداول", "Tables read"), state="complete", expanded=False)
    state["name"] = f"{_safe_stem(uploaded.name)}.xlsx"
    state["summary"] = {
        "rows": len(state.get("rows") or []),
        "figures": len(state.get("figures") or []),
    }
    if _restore_review_session(state):
        st.toast(_t("تم استئناف جلسة المراجعة", "Review session resumed"))
    st.session_state[_EXCEL_RESULT] = state
    st.toast(_t("تم إنشاء ملف إكسل", "Excel file ready"))


_EXCEL_MODES = (
    ("auto", "تلقائي"),
    ("grid", "شبكة الخطوط"),
    ("words", "إحداثيات الكلمات"),
    ("ocr", "مسح ضوئي"),
)
_EXCEL_MODES_EN = {"auto": "Auto", "grid": "Ruled grid", "words": "Word positions", "ocr": "Scan"}


def _extraction_modes_guide() -> None:
    """A short Arabic explanation of the four extraction modes."""
    with st.expander("دليل أوضاع الاستخراج", expanded=False):
        st.markdown(
            """
**اللغة والاتجاه.** «تلقائي / مختلط» يتبع حروف الجدول. «عربي» يفتح الورقة من اليمين ويحاذي النص يميناً. «إنجليزي» يفتحها من اليسار.

**تلقائي.** الخيار الأول. يختار لكل صفحة الطريقة الأنسب حسب النص المضمّن، أو خطوط الجدول، أو كون الصفحة صورة.

**شبكة الخطوط.** عندما تكون حدود الجدول مرسومة بوضوح. الخانة الفارغة تبقى في عمودها، والفراغ في منتصف الصفحة أو صف المجموع أو ترويسة مكررة لا يزحزح الأعمدة المجاورة.

**إحداثيات الكلمات.** عندما تكون الخطوط مفقودة أو باهتة أو يقطعها فراغ أو عدّاد فرعي. تُثبَّت الكلمة داخل حدود عمودها الأفقي، ولا تنتقل إلى العمود المجاور إذا كان فارغاً.

**مسح ضوئي.** للصفحات المصورة، أو عندما تضيع خانة أو رقم أو تاريخ في القراءة العادية.

**بدون تخمين.** فراغ أو خط أو صف مجموع في منتصف الصفحة يقسمها إلى شريط أعلى وشريط أسفل. الترويسة والفاصل يُعزلان قبل تصحيح الأسماء. التاريخ واللون والصنع لا يتكرران من الصف المجاور، والخانة الفارغة تبقى فارغة وتظهر في الملاحظات.

إعادة قراءة نطاق صفوف تعيد استخراج الشريط الرأسي لتلك الصفوف فقط، وتترك باقي الصفحة وباقي الصفحات كما هي. عدد الصفوف المستخرجة وعدد المركبات ذات اللوحة يظهر لكل صفحة.
            """
        )


def _page_column_name(columns: list[str]) -> str | None:
    for name in columns:
        folded = str(name).replace(" ", "")
        if folded in {"رقمالصفحة", "Page"} or folded.lower() in {"page", "pageno"}:
            return str(name)
    return None


def _frame_for_page(result: dict, page) -> "pd.DataFrame":
    columns = list(result.get("columns") or [])
    rows = result.get("rows") or []
    numbers = result.get("page_numbers") or []
    if page == "all":
        visible = rows
    else:
        visible = [row for row, number in zip(rows, numbers) if int(number) == int(page)]
    padded = [list(row) + [""] * max(0, len(columns) - len(row)) for row in visible]
    if not columns:
        return pd.DataFrame()
    frame = pd.DataFrame(padded, columns=columns).fillna("").astype(str)
    if len(frame):
        frame.index = range(1, len(frame) + 1)
    return frame


def _commit_excel_edit(result: dict, edited: "pd.DataFrame", page) -> None:
    """Write the editor back into the page-tagged rows. Other pages stay as they are."""
    columns = list(result.get("columns") or [])
    if not columns or edited is None:
        return
    records = edited.fillna("").astype(str).values.tolist()
    records = [list(row)[: len(columns)] + [""] * max(0, len(columns) - len(row)) for row in records]
    if page == "all":
        page_name = _page_column_name(columns)
        page_at = columns.index(page_name) if page_name in columns else None
        numbers = []
        previous = list(result.get("page_numbers") or [])
        for index, row in enumerate(records):
            fallback = previous[index] if index < len(previous) else (previous[-1] if previous else 1)
            if page_at is None:
                numbers.append(int(fallback))
                continue
            digits = re.sub(r"\D", "", row[page_at])
            numbers.append(int(digits) if digits else int(fallback))
        result["rows"] = records
        result["page_numbers"] = numbers
        return
    page_no = int(page)
    # The selected page is replaced. Rows the user added stay on that page.
    edited_table = ExtractedTable(columns, records, None, [page_no] * len(records))
    merged, rows, numbers = replace_page_rows(
        columns,
        list(result.get("rows") or []),
        list(result.get("page_numbers") or []),
        [edited_table],
        page_no,
    )
    result["columns"] = merged
    result["rows"] = rows
    result["page_numbers"] = numbers


def _rebuild_excel_bytes(result: dict) -> bytes:
    if not result.get("rows") and not result.get("figures"):
        result["bytes"] = b""
        return b""
    with conversion_workspace("pdf-excel-edit-") as root:
        target = root / "edited.xlsx"
        write_edited_excel(
            list(result.get("columns") or []),
            list(result.get("rows") or []),
            list(result.get("page_numbers") or []),
            target,
            result.get("kind") or "",
            result.get("figures"),
            strict=bool(result.get("strict", True)),
            validation=result.get("validation"),
            direction=str(result.get("direction") or "auto"),
            provenance=result.get("provenance"),
            suggestions=result.get("suggestions"),
            raw_readings=result.get("raw_readings"),
            developer=bool(result.get("developer")),
            audit=result.get("audit"),
        )
        payload = read_output(target)
    result["bytes"] = payload
    result["summary"] = {
        "rows": len(result.get("rows") or []),
        "figures": len(result.get("figures") or []),
    }
    return payload


def _rescan_excel_page(result: dict, page: int, mode: str) -> None:
    data = result.get("pdf") or b""
    _require_pdf(data)
    with conversion_workspace("pdf-excel-page-") as root:
        source = root / "page.pdf"
        source.write_bytes(data)
        tables = extract_page_tables(
            source,
            int(page),
            result.get("password") or "",
            mode,
            result.get("kind") or "register",
            strict=bool(result.get("strict", True)),
        )
    columns, rows, numbers = replace_page_rows(
        list(result.get("columns") or []),
        list(result.get("rows") or []),
        list(result.get("page_numbers") or []),
        tables,
        int(page),
    )
    result["columns"] = columns
    result["rows"] = rows
    result["page_numbers"] = numbers
    result["revision"] = int(result.get("revision") or 0) + 1


def _page_rows_of(result: dict, page: int) -> list[list[str]]:
    return [
        list(row)
        for row, number in zip(result.get("rows") or [], result.get("page_numbers") or [])
        if int(number) == int(page)
    ]


def _rescan_excel_rows(result: dict, page: int, mode: str, start: int, end: int) -> None:
    """Re-read one vertical band and replace only that row span."""
    data = result.get("pdf") or b""
    _require_pdf(data)
    page_rows = _page_rows_of(result, page)
    with conversion_workspace("pdf-excel-band-") as root:
        source = root / "page.pdf"
        source.write_bytes(data)
        tables = extract_row_band(
            source,
            int(page),
            page_rows,
            list(result.get("columns") or []),
            int(start),
            int(end),
            result.get("password") or "",
            mode,
            result.get("kind") or "register",
            strict=bool(result.get("strict", True)),
        )
    columns, rows, numbers = replace_row_range(
        list(result.get("columns") or []),
        list(result.get("rows") or []),
        list(result.get("page_numbers") or []),
        int(page),
        int(start),
        int(end),
        tables,
    )
    result["columns"] = columns
    result["rows"] = rows
    result["page_numbers"] = numbers
    result["revision"] = int(result.get("revision") or 0) + 1


def _excel_row_tools(token: str, row_count: int, pdf_ready: bool, strict: bool = False):
    """Row span inputs and the quick actions for the selected page."""
    st.markdown(f'<div class="section-label">{_t("صف أو نطاق داخل الصفحة", "A row or range on the page")}</div>', unsafe_allow_html=True)
    st.caption(_t("الرقم 1 هو أول صف ظاهر في هذه الصفحة. النطاق يشمل البداية والنهاية.", "Row 1 is the first row shown on this page. The range includes both ends."))
    start_box, end_box = st.columns(2)
    start_key = f"excel_row_start_{token}"
    end_key = f"excel_row_end_{token}"
    start_cap = max(row_count, int(st.session_state.get(start_key, 1) or 1))
    end_cap = max(row_count, int(st.session_state.get(end_key, 1) or 1))
    with start_box:
        start = st.number_input(_t("من صف", "From row"), min_value=1, max_value=start_cap, value=1, step=1, key=start_key)
    with end_box:
        end = st.number_input(_t("إلى صف", "To row"), min_value=1, max_value=end_cap, value=1, step=1, key=end_key)
    band_col, date_col, fill_col = st.columns(3)
    merge_col, drop_col, _spare = st.columns(3)
    with band_col:
        band = st.button(
            _t("إعادة قراءة النطاق", "Re-read the range"),
            key="excel_rescan_rows",
            width="stretch",
            disabled=not pdf_ready,
            help=_t("يعيد استخراج الشريط الرأسي لهذه الصفوف بالوضع المختار.", "Reads the band of these rows again with the chosen mode."),
        )
    with date_col:
        fix_dates = st.button(_t("تصحيح التواريخ", "Fix dates"), key="excel_fix_dates", width="stretch")
    with fill_col:
        fill_above = st.button(
            _t("ملء الفراغ من الأعلى", "Fill blanks from above"),
            key="excel_fill_above",
            width="stretch",
            disabled=strict,
            help=_t("ينسخ اللون أو الصنع أو السنة من الصف الأعلى داخل هذه الصفحة. يتوقف عندما يكون «بدون تخمين» مفعّلاً.", "Copies the colour, make or year from the row above on this page. Off while \"No guessing\" is on."),
        )
    with merge_col:
        merge_rows = st.button(_t("دمج في الصف الأعلى", "Merge into the row above"), key="excel_merge_rows", width="stretch")
    with drop_col:
        drop_rows = st.button(_t("حذف النطاق", "Delete the range"), key="excel_drop_rows", width="stretch")
    return start, end, band, fix_dates, fill_above, merge_rows, drop_rows


def _excel_count_frame(result: dict) -> pd.DataFrame:
    """Extracted rows, plated vehicles, and header/gap rows for every page."""
    audits = {
        item["page"]: item
        for item in page_audit(
            list(result.get("columns") or []),
            list(result.get("rows") or []),
            list(result.get("page_numbers") or []),
        )
    }
    page_count = int(result.get("page_count") or 0)
    numbers = range(1, page_count + 1) if page_count else sorted(audits)
    records = []
    for number in numbers:
        item = audits.get(int(number), {})
        records.append(
            {
                "الصفحة": int(number),
                "صفوف مستخرجة": int(item.get("extracted") or 0),
                "مركبات بلوحة": int(item.get("plated") or 0),
                "ترويسة أو فاصل": int(item.get("separators") or 0),
            }
        )
    return pd.DataFrame(records)


def _tiers(result: dict) -> dict[str, list[dict]]:
    """Green, amber, and red. Cached until a cell changes, then the dismissed red cells drop out."""
    stamp = int(result.get("revision") or 0)
    cached = result.get("tier_cache")
    if isinstance(cached, dict) and cached.get("stamp") == stamp:
        tiers = cached["tiers"]
    else:
        if not result.get("print_date") and result.get("pdf"):
            result["print_date"] = read_print_date(result.get("pdf") or b"", result.get("password") or "")
        tiers = classify_cells(
            list(result.get("columns") or []),
            list(result.get("rows") or []),
            list(result.get("page_numbers") or []),
            str(result.get("print_date") or ""),
            result.get("provenance") or {},
            result.get("suggestions") or {},
            result.get("raw_readings") or {},
            result.get("pdf") or b"",
            result.get("baselines") or {},
            result.get("column_spans") or {},
        )
        result["tier_cache"] = {"stamp": stamp, "tiers": tiers}
    red_done = set(result.get("red_done") or [])
    yellow_done = set(result.get("yellow_done") or [])
    if not red_done and not yellow_done:
        return tiers
    return {
        **tiers,
        "red": [
            item
            for item in tiers["red"]
            if f"{item['page']}|{item['plate']}|{item['field']}" not in red_done
        ],
        "yellow": [
            item
            for item in tiers.get("yellow") or []
            if f"{item['page']}|{item['plate']}|{item['field']}" not in yellow_done
        ],
    }


def _issues(result: dict) -> list[dict]:
    """Mandatory review only. Green and amber are accepted."""
    return list(_tiers(result)["red"])


def _sheet_edits(columns: list[str], rows: list[list[str]], before: list[list[str]]) -> list[tuple[int, int, str]]:
    """Cells whose text changed. Excluded rows stay on their own sheet."""
    found: list[tuple[int, int, str]] = []
    for row_index, (old, new) in enumerate(zip(before, rows)):
        width = max(len(old), len(new))
        for column in range(width):
            old_text = blank_text(old[column] if column < len(old) else "")
            new_text = blank_text(new[column] if column < len(new) else "")
            if old_text != new_text:
                found.append((row_index, column, new_text))
    del columns
    return found


def _patch_excel_bytes(payload: bytes, columns: list[str], rows: list[list[str]], edits: list[tuple[int, int, str]]) -> bytes:
    """Change the edited cells in the workbook that is already on screen."""
    from openpyxl import load_workbook

    book = load_workbook(BytesIO(payload))
    sheet = book[book.sheetnames[0]]
    headers = [str(cell.value or "").replace("\u200e", "") for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
    excel_row = 1
    excel_row_of: dict[int, int] = {}
    for index, row in enumerate(rows):
        if _nondata_kind(list(row), columns):
            continue
        excel_row += 1
        excel_row_of[index] = excel_row
    for row_index, column, value in edits:
        target = excel_row_of.get(row_index)
        if target is None or column >= len(columns):
            continue
        header = str(columns[column])
        try:
            sheet_column = headers.index(header) + 1
        except ValueError:
            sheet_column = column + 1
        kind = _export_column_kind(header)
        if kind == "date":
            written = _protect_excel_date(value) or blank_text(value)
        elif kind == "number":
            number = _coerce_excel_number(value)
            written = number if number is not None else blank_text(value)
        else:
            written = blank_text(value)
        sheet.cell(target, sheet_column).value = written
    output = BytesIO()
    book.save(output)
    return output.getvalue()


def _mark_action(result: dict, started: float, edits: list[tuple[int, int, str]] | None = None) -> None:
    """An edit stays in the table. The workbook is built when Download is pressed."""
    if edits:
        result["dirty"] = True
    elapsed = int((time.perf_counter() - started) * 1000)
    result["last_ms"] = elapsed
    recent = [int(item) for item in (result.get("action_ms") or [])]
    recent.append(elapsed)
    result["action_ms"] = recent[-12:]
    if elapsed >= 300:
        result["done_note"] = _t(f"تم ✓ ({max(1, round(elapsed / 1000))} ث)", f"Done ✓ ({max(1, round(elapsed / 1000))} s)")


def _notes_column(columns: list[str]) -> int | None:
    return next((index for index, name in enumerate(columns) if "ملاحظ" in str(name)), None)


def _clear_changed_notes(columns: list[str], rows: list[list[str]], edits: list[tuple[int, int, str]]) -> None:
    fields = {index: name for name, index in _vehicle_field_at(columns).items()}
    seen: set[tuple[int, str]] = set()
    for row_index, column, _value in edits:
        field = fields.get(column)
        if not field or (row_index, field) in seen or row_index < 0 or row_index >= len(rows):
            continue
        seen.add((row_index, field))
        clear_field_note(columns, rows[row_index], field)


def _write_cells(
    result: dict,
    changes: list[tuple[dict, str]],
    *,
    reclassify: bool = False,
    learn: bool = True,
) -> list[dict]:
    """
    Write the chosen text into the listed cells. One undo step covers the batch.

    A reviewed cell leaves the queue through the done lists; the cells are
    not classified again (that pass reads every row and every crop and was
    what made each answer slow). Bulk tools that change many rows at once
    ask for `reclassify=True`.
    """
    rows = result.get("rows") or []
    columns = list(result.get("columns") or [])
    notes_at = _notes_column(columns)
    batch: list[dict] = []
    original_notes: dict[int, str] = {}
    for item, new_value in changes:
        row_index = int(item["row_index"])
        column = int(item["index"])
        if row_index < 0 or row_index >= len(rows):
            continue
        row = rows[row_index]
        while len(row) <= column:
            row.append("")
        before = blank_text(row[column])
        cleaned = blank_text(new_value)
        if before == cleaned:
            continue
        if notes_at is not None and row_index not in original_notes:
            original_notes[row_index] = blank_text(row[notes_at] if notes_at < len(row) else "")
        row[column] = cleaned
        field = str(item.get("field") or "")
        if field:
            clear_field_note(columns, row, field)
        page_no = int(item["page"])
        plate = str(item.get("plate") or "")
        source_key = f"{page_no}|{plate}|{field}" if field and plate else ""
        provenance = result.setdefault("provenance", {})
        suggestions = result.setdefault("suggestions", {})
        raw_readings = result.setdefault("raw_readings", {})
        previous_source = provenance.get(source_key, "") if source_key else ""
        previous_suggestion = suggestions.get(source_key, "") if source_key else ""
        if source_key:
            if source_key not in raw_readings and before:
                raw_readings[source_key] = before
            provenance[source_key] = "manual"
            suggestions[source_key] = cleaned
        batch.append(
            {
                "row_index": row_index,
                "page": page_no,
                "plate": plate,
                "field": field,
                "column": column,
                "before": before,
                "after": cleaned,
                "notes_at": notes_at,
                "notes_before": original_notes.get(row_index, ""),
                "provenance_before": previous_source,
                "suggestion_before": previous_suggestion,
                "source_key": source_key,
            }
        )
        _remember_audit(result, page_no, plate, field, before, cleaned)
        if learn:
            remember_correction(field, before, cleaned)
    if not batch:
        return []
    result.setdefault("undo", []).append(batch)
    _touch_edit(result, reclassify)
    if reclassify:
        result["pending_undo"] = False
    _save_review_session(result)
    return batch


def _undo_last(result: dict, reclassify: bool = True) -> list[tuple[int, int, str]]:
    """Put back the last saved batch and return the cells that changed."""
    batches = result.get("undo") or []
    if not batches:
        return []
    batch = batches.pop()
    rows = result.get("rows") or []
    edits: list[tuple[int, int, str]] = []
    for change in batch:
        row_index = change.get("row_index")
        if row_index is None or int(row_index) >= len(rows):
            continue
        row = rows[int(row_index)]
        column = int(change["column"])
        while len(row) <= column:
            row.append("")
        restored = change.get("before") or ""
        row[column] = restored
        notes_at = change.get("notes_at")
        if notes_at is not None:
            while len(row) <= int(notes_at):
                row.append("")
            row[int(notes_at)] = change.get("notes_before") or ""
        source_key = str(change.get("source_key") or "")
        if source_key:
            provenance = result.setdefault("provenance", {})
            suggestions = result.setdefault("suggestions", {})
            previous = str(change.get("provenance_before") or "")
            if previous:
                provenance[source_key] = previous
            else:
                provenance.pop(source_key, None)
            previous_idea = str(change.get("suggestion_before") or "")
            if previous_idea:
                suggestions[source_key] = previous_idea
            else:
                suggestions.pop(source_key, None)
        edits.append((int(row_index), column, str(restored)))
        _remember_audit(
            result,
            change.get("page"),
            str(change.get("plate") or ""),
            str(change.get("field") or ""),
            str(change.get("after") or ""),
            str(restored),
        )
    _touch_edit(result, reclassify)
    _save_review_session(result)
    return edits


def _plates_on_page(result: dict, page: int) -> list[str]:
    columns = list(result.get("columns") or [])
    plate_at = next((index for index, name in enumerate(columns) if "لوحة" in str(name)), None)
    pages = list(result.get("page_numbers") or [])
    found: list[str] = []
    for index, row in enumerate(result.get("rows") or []):
        if index >= len(pages) or int(pages[index]) != int(page):
            continue
        if plate_at is None or plate_at >= len(row):
            found.append("")
        else:
            found.append(str(row[plate_at]).strip())
    return found


def _review_image(result: dict, page: int, plate: str, field: str) -> bytes:
    """Full-width row strip. A missing Y is taken from the other rows on the page."""
    del field
    data = result.get("pdf") or b""
    y_value = interpolate_row_y(
        result.get("baselines") or {},
        int(page),
        _plates_on_page(result, int(page)),
        str(plate),
    )
    if not data or y_value <= 0:
        return b""
    digest = hashlib.sha1(data).hexdigest()
    return _cached_row_image(digest, data, int(page), round(y_value, 2))


@st.cache_data(show_spinner=False)
def _cached_row_image(digest: str, data: bytes, page: int, y_value: float) -> bytes:
    del digest
    return crop_context_png(data, page, y_value, contrast=True)


def _prefetch_crop(result: dict, items: list[dict], cursor: int) -> None:
    """The next row's picture is ready before the user presses the button."""
    for item in items[cursor : cursor + 2]:
        _review_image(result, int(item["page"]), str(item["plate"]), str(item["field"]))


_FIELD_LABELS = {
    "plate": "رقم اللوحة",
    "make": "الصنع",
    "year": "السنة",
    "color": "اللون",
    "date": "انتهاء التأمين",
    "purpose": "غرض الترخيص",
    "admin": "رقم إداري",
}
_FIELD_LABELS_EN = {
    "plate": "Plate number",
    "make": "Make",
    "year": "Year",
    "color": "Colour",
    "date": "Insurance expiry",
    "purpose": "Licence purpose",
    "admin": "Admin number",
}


def _field_label(field: object) -> str:
    """A field's name on screen. The workbook and its audit keep the Arabic names."""
    names = _FIELD_LABELS_EN if _en() else _FIELD_LABELS
    return names.get(field, field)


# Column headings of the review tables: the frames keep their Arabic keys,
# only the heading shown changes.
_COLUMN_EN = {
    "تحديد": "Select", "الصفحة": "Page", "اللوحة": "Plate", "الحقل": "Field", "الاقتراح": "Suggestion",
    "القيمة": "Value", "السبب": "Reason", "قبل": "Before", "بعد": "After",
    "صفوف مستخرجة": "Rows read", "مركبات بلوحة": "Vehicles with a plate", "ترويسة أو فاصل": "Header or separator",
}


def _headings(frame, config: dict | None = None) -> dict:
    """Column settings that show English headings on the English page."""
    config = dict(config or {})
    if not _en():
        return config
    for name in list(getattr(frame, "columns", [])):
        english = _COLUMN_EN.get(str(name))
        if english and name not in config:
            config[name] = st.column_config.Column(english)
    return config


# Reasons and lines written by the review engine in Arabic, shown in English.
_PHRASES_EN = (
    (r"✅ لا توجد خلايا تحتاج مراجعة", "✅ No cells need review"),
    (r"⚠ (\d+) خلية تحتاج مراجعة", r"⚠ \1 cells need review"),
    (r"✅ العدد مطابق: (\S+) من (\S+)", r"✅ Count matches: \1 of \2"),
    (r"⚠ العدد: (\S+) من (\S+)", r"⚠ Count: \1 of \2"),
    (r"✅ عدد المركبات: (\S+)", r"✅ Vehicles: \1"),
    (r"✅ تم استخراج الجدول", "✅ Table extracted"),
    (r"تم (\d+) من (\d+) خلية · باقي ≈ (\S+) دقيقة", r"\1 of \2 cells done · about \3 min left"),
    (r"نعم، الـ (\d+) المتبقية كلها", r"Yes, the remaining \1 are all"),
    (r"صفحة (\d+): المرور الأول وجد (\S+)، والباقي استُعيد بإعادة القراءة", r"Page \1: the first pass found \2; the rest came back on a second read"),
    (r"صفحة (\d+): المرور الأول وجد (\S+)، والناتج (\S+)", r"Page \1: the first pass found \2; the result is \3"),
    (r"قراءتان متفقتان", "Two readings agree"),
    (r"مقبول، ضمن العينة", "Acceptable, in the sample"),
    (r"لون غير واضح", "Colour unclear"),
    (r"صنع غير واضح", "Make unclear"),
    (r"لون قليل في المجموعة", "Rare colour in the group"),
    (r"صنع قليل في المجموعة", "Rare make in the group"),
    (r"تاريخ ناقص أو غير مقروء", "Date incomplete or unreadable"),
    (r"تاريخ أقدم من تاريخ الطباعة", "Date older than the print date"),
    (r"تاريخ قليل في المجموعة", "Rare date in the group"),
    (r"سنة غير صالحة", "Invalid year"),
    (r"تاريخ بجانب لون مختلف", "Date next to a different colour"),
    (r"تاريخ بجانب صنع غير واضح", "Date next to an unclear make"),
    (r"لونه مختلف عن الصفوف حوله", "Colour differs from the rows around it"),
    (r"تاريخه مختلف عن الصفين حوله", "Date differs from the two rows around it"),
    (r"شكل اللون لا يشبه بقية الخلايا", "The colour looks unlike the other cells"),
    (r"شكل التاريخ لا يشبه بقية الخلايا", "The date looks unlike the other cells"),
    (r"شكل الصنع لا يشبه بقية الخلايا", "The make looks unlike the other cells"),
    (r"شكله لا يشبه بقية الخلايا", "It looks unlike the other cells"),
    (r"بين قيمتين مختلفتين عن الجوار", "Between two values unlike its neighbours"),
    (r"الرؤية تختلف عن القراءة", "The vision model disagrees with the reading"),
    (r"يختلف عن السائد في الصفحة \(([^)]*)\)", r"Differs from most of the page (\1)"),
    (r"تاريخ نادر", "Rare date"),
    (r"جوار نفس الصفحة والمجموعة", "Neighbours on the same page and group"),
    (r"قراءة المقطع", "Reading of the cell"),
    (r"اتفاق المحركين", "Both engines agree"),
    (r"أقدم من تاريخ طباعة الكشف", "Older than the list's print date"),
    (r"أقدم من سنة المركبة", "Older than the vehicle's year"),
    (r"أكبر من سنة الكشف", "Later than the list's year"),
    (r"قيمة غير معروفة", "Unknown value"),
    (r"طبقة نص", "text layer"),
    (r"نص غير مقروء", "unreadable text"),
    (r"^مسح$", "scan"),
    (r"^فارغة?$", "empty"),
    (r"are all فارغة$", "are all empty"),
    (r"طبقة النص مربعات أو رموز غير مقروءة، وقُرئت الصفحة المصورة بالتعرف الضوئي\.", "The text layer is boxes or unreadable symbols, so the page picture was read with OCR."),
    (r"تعذر التعرف على أعمدة المركبات\.", "The vehicle columns could not be recognised."),
    (r"قائمة فارغة لا تعني أن الملف سليم\.", "An empty list does not mean the file is right."),
    (r"^document too small", "Document too small"),
    (r" و ", " and "),
)


def _shown(text: object) -> str:
    """An engine line on screen, in English on the English page. Data values stay as read."""
    value = str(text or "")
    if not _en() or not value:
        return value
    for pattern, english in _PHRASES_EN:
        value = re.sub(pattern, english, value)
    return value


_EMPTY = "فارغة"


def _empty_word() -> str:
    return _t(_EMPTY, "empty")


def _clip_batch(result: dict, items: list[dict]) -> None:
    """Accept the safe track only: two readings of the same cell agree."""
    pairs = [(item, value) for item, value in clip_acceptances(items) if item.get("track") in {None, "safe"}]
    pairs = [(item, value) for item, value in pairs if item.get("track") != "exception"]
    if not pairs:
        st.caption(_t("لا توجد قراءة آمنة. الاستثناء يُراجع من صورته، بلا قبول جماعي.", "No safe readings. An exception is checked from its picture, never in a batch."))
        return
    st.caption(_t(f"{len(pairs)} قراءة متفق عليها بين قراءتين. الاستثناءات ليست في هذا الزر.", f"{len(pairs)} cells where two readings agree. Exceptions are not in this button."))
    if st.button(_t("قبول كل القراءات الآمنة", "Accept all safe readings"), type="primary", key="accept_all_clips", width="stretch"):
        started = time.perf_counter()
        written = _write_cells(result, [(item, value) for item, value in pairs], reclassify=True)
        result["review_cursor"] = 0
        _mark_action(
            result,
            started,
            [(int(change["row_index"]), int(change["column"]), str(change["after"])) for change in written],
        )
        st.session_state[_EXCEL_RESULT] = result
        _rerun_review()
    frame = pd.DataFrame(
        [
            {
                "تحديد": False,
                "الصفحة": int(item["page"]),
                "اللوحة": item.get("plate") or "",
                "الحقل": _field_label(item.get("field")),
                "الاقتراح": value,
            }
            for item, value in pairs
        ]
    )
    edited = st.data_editor(
        frame,
        hide_index=True,
        width="stretch",
        height=220,
        num_rows="fixed",
        column_config=_headings(frame, {
            "تحديد": st.column_config.CheckboxColumn(_t("تحديد", "Select")),
            "الاقتراح": st.column_config.TextColumn(_t("الاقتراح", "Suggestion"), disabled=True),
        }),
        key=f"clip_picker_{result.get('revision', 0)}",
    )
    if st.button(_t("قبول القراءات الآمنة المحددة", "Accept the selected safe readings"), key="accept_picked_clips"):
        flags = edited["تحديد"].tolist() if edited is not None and "تحديد" in getattr(edited, "columns", []) else []
        picked = [
            (item, value)
            for flag, (item, value) in zip(flags, pairs)
            if flag is True or str(flag).strip().lower() in {"true", "1", "yes"}
        ]
        if not picked:
            st.warning(_t("لم يُحدَّد صف.", "No row selected."))
            return
        started = time.perf_counter()
        written = _write_cells(result, picked, reclassify=True)
        result["review_cursor"] = 0
        _mark_action(
            result,
            started,
            [(int(change["row_index"]), int(change["column"]), str(change["after"])) for change in written],
        )
        st.session_state[_EXCEL_RESULT] = result
        _rerun_review()


def _shown_value(item: dict) -> str:
    ideas = [blank_text(value) for value in item.get("suggestions") or [] if blank_text(value)]
    return ideas[0] if ideas else blank_text(item.get("value"))


def _red_groups(items: list[dict]) -> list[dict]:
    """One crop per row. The first cell keeps the risk order of the red list."""
    groups: list[dict] = []
    seen: dict[tuple[int, str], dict] = {}
    for item in items:
        key = (int(item["page"]), str(item["plate"]))
        group = seen.get(key)
        if group is None:
            group = {"page": key[0], "plate": key[1], "row_index": item["row_index"], "cells": []}
            seen[key] = group
            groups.append(group)
        group["cells"].append(item)
    return groups


def _big(text: str, size: int = 22) -> None:
    st.markdown(f'<p style="font-size:{size}px;margin:0.2rem 0">{text}</p>', unsafe_allow_html=True)


def _boxed_review_image(result: dict, item: dict) -> bytes:
    """The row, plus the lines above and below, with a red box on this cell."""
    page = int(item["page"])
    plate = str(item["plate"])
    field = str(item["field"])
    data = result.get("pdf") or b""
    y_value = interpolate_row_y(
        result.get("baselines") or {},
        page,
        _plates_on_page(result, page),
        plate,
    )
    spans = (result.get("column_spans") or {}).get(str(page)) or {}
    box = spans.get(field)
    if field == "date" and not box and spans.get("color"):
        box = (8.0, max(16.0, float(spans["color"][0]) - 8.0))
    if not data or y_value <= 0:
        return b""
    if box:
        return crop_context_png(data, page, y_value, float(box[0]), float(box[1]), contrast=True)
    return _review_image(result, page, plate, field)


def _quick_picks(result: dict, item: dict) -> list[str]:
    """Other values from the same page, then the suggestions. The current reading is left out."""
    current = blank_text(item.get("value")).replace("\u200e", "")
    found: list[str] = []
    for value in item.get("suggestions") or []:
        text = blank_text(value).replace("\u200e", "")
        if text and text != current and text not in found:
            found.append(text)
    columns = list(result.get("columns") or [])
    fields = _vehicle_field_at(columns)
    index = fields.get(str(item.get("field") or ""))
    counts: dict[str, int] = {}
    for row, page in zip(result.get("rows") or [], result.get("page_numbers") or []):
        if int(page) != int(item["page"]) or index is None or index >= len(row):
            continue
        text = blank_text(row[index]).replace("\u200e", "")
        if text and text != current:
            counts[text] = counts.get(text, 0) + 1
    for text in sorted(counts, key=lambda name: (-counts[name], name)):
        if text not in found:
            found.append(text)
    return found[:8]


def ui_text(value: object) -> str:
    """Dates and digits stay left-to-right inside the Arabic page."""
    text = blank_text(value).replace("\u200e", "").replace("\u2066", "").replace("\u2069", "")
    if any(char.isdigit() for char in text):
        return f"\u2066{text}\u2069"
    return text


def _card_header(item: dict) -> str:
    label = _field_label(item.get("field"))
    return _t(
        f"لوحة {ui_text(item.get('plate'))} · صفحة {ui_text(item.get('page'))} · {label}",
        f"Plate {ui_text(item.get('plate'))} · page {ui_text(item.get('page'))} · {label}",
    )


def _row_y(result: dict, item: dict) -> float:
    """The plate's own baseline. A missing one is not borrowed from another row."""
    stored = float(item.get("y") or 0)
    if stored > 0:
        return stored
    return float((result.get("baselines") or {}).get(f"{int(item['page'])}|{item.get('plate')}") or 0)


def _page_bank(result: dict):
    return ensure_page_bank(result.get("pdf") or b"")


def _card_image(result: dict, item: dict) -> bytes:
    """Slice the cached page. A click does not open the PDF."""
    bank = _page_bank(result)
    if bank is None or not bank.ready:
        return b""
    page = int(item["page"])
    spans = (result.get("column_spans") or {}).get(str(page)) or {}
    return card_png(
        bank, page, _row_y(result, item), str(item.get("field") or ""), spans, result.get("baselines") or {},
        guessed=_row_guessed(result, item),
    )


def _row_guessed(result: dict, item: dict) -> bool:
    """The row's place was worked out from its neighbours: its plate was not read on the page."""
    return bool((result.get("baselines") or {}).get(f"guess|{int(item['page'])}|{item.get('plate')}"))


def _prefetch_cards(result: dict, items: list[dict], cursor: int) -> None:
    for item in items[cursor : cursor + 4]:
        _card_image(result, item)


def _images_ready(result: dict) -> bool:
    bank = _page_bank(result)
    if bank is not None and bank.ready:
        return True
    st.info(_t("جاري تجهيز صور الصفحات، يرجى الانتظار", "Preparing the page images, please wait"))

    @st.fragment(run_every=1)
    def _refresh_images() -> None:
        current = _page_bank(result)
        if current is not None and current.ready:
            st.rerun(scope="app")

    _refresh_images()
    return False


def _remember_item_crop(result: dict, item: dict, value: str) -> None:
    """Keep the crop of a cell the user just confirmed, from the cached page."""
    if not blank_text(value):
        return
    bank = _page_bank(result)
    if bank is None or not bank.ready:
        return
    try:
        page = int(item["page"])
        spans = (result.get("column_spans") or {}).get(str(page)) or {}
        image = cell_ink(bank, page, _row_y(result, item), str(item.get("field") or ""), spans, result.get("baselines") or {})
        remember_crop(str(item.get("field") or ""), value, image)
    except Exception:
        return


def _advance(result: dict, item: dict, new_value: str | None) -> None:
    started = time.perf_counter()
    confirmed = blank_text(item.get("value")) if new_value is None else blank_text(new_value)
    _remember_item_crop(result, item, confirmed)
    identity = f"{item['page']}|{item['plate']}|{item['field']}"
    done = list(result.get("red_done") or [])
    if identity not in done:
        done.append(identity)
    result["red_done"] = done
    result["red_asking"] = ""
    result["red_cursor"] = int(result.get("red_cursor") or 0) + 1
    written = []
    if new_value is not None and blank_text(new_value) != blank_text(item.get("value")):
        written = _write_cells(result, [(item, new_value)])
    _mark_action(
        result,
        started,
        [(int(change["row_index"]), int(change["column"]), str(change["after"])) for change in written],
    )
    st.session_state[_EXCEL_RESULT] = result
    _rerun_review()


def _vision_log_path() -> Path:
    override = os.environ.get("PDF_TOOL_VISION_LOG", "").strip()
    if override:
        return Path(override)
    try:
        from engine.paths import using_app_data, vision_dir

        if using_app_data():
            return vision_dir() / "vision_log.jsonl"
    except Exception:
        pass
    return Path(__file__).resolve().parent / "vision_log.jsonl"


def _vision_cache_dir() -> Path:
    try:
        from engine.paths import using_app_data, vision_dir

        if using_app_data():
            return vision_dir()
    except Exception:
        pass
    return Path(__file__).resolve().parent / ".vision_cache"


def _run_vision_batch(result: dict, items: list[dict], api_key: str) -> None:
    """Read red and yellow cell crops only. Results are cached and every call is logged."""
    from core.excel_converter import vision_read_crop

    bank = _page_bank(result)
    if bank is None or not bank.ready:
        result["vision_running"] = False
        return
    folder = _vision_cache_dir()
    folder.mkdir(exist_ok=True)
    readings = dict(result.get("vision") or {})
    log_path = _vision_log_path()
    for item in items:
        identity = _item_identity(item)
        page = int(item["page"])
        spans = (result.get("column_spans") or {}).get(str(page)) or {}
        png = cell_png(bank, page, _row_y(result, item), str(item.get("field") or ""), spans, result.get("baselines") or {})
        if not png:
            continue
        digest = hashlib.sha1(png).hexdigest()
        cached = folder / f"{digest}.txt"
        was_cached = cached.is_file()
        if was_cached:
            text = cached.read_text(encoding="utf-8").strip()
        else:
            text = vision_read_crop(png, str(item.get("field") or ""), api_key).strip()
            cached.write_text(text, encoding="utf-8")
        readings[identity] = text
        with log_path.open("a", encoding="utf-8") as handle:
            handle.write(
                json.dumps(
                    {
                        "cell": identity,
                        "field": item.get("field"),
                        "ocr": blank_text(item.get("value")),
                        "vision": text,
                        "cached": was_cached,
                    },
                    ensure_ascii=False,
                )
                + "\n"
            )
    result["vision"] = readings
    result["vision_running"] = False


def _offer_vision(result: dict, items: list[dict]) -> None:
    """Off until the reviewer agrees. The desktop app never sends a crop anywhere."""
    if os.environ.get("PDF_TOOL_OFFLINE") == "1":
        st.caption(_t("التطبيق يعمل دون اتصال. لا تُرسل صور الخلايا إلى أي خدمة.", "The app works offline. Cell images are not sent anywhere."))
        return
    st.caption(_t("نموذج الرؤية اختياري ومطفأ. لا يُرسل شيء قبل الموافقة.", "The vision model is optional and off. Nothing is sent before you agree."))
    opted = st.checkbox(_t("إرسال صور الخلايا الحمراء والصفراء إلى نموذج رؤية", "Send the red and yellow cell images to a vision model"), value=False, key="vision_opt_in")
    if not opted:
        result["vision_consent"] = False
        return
    st.warning(
        _t(
            "بالموافقة تُرسل فقط صورة الخلية الحمراء أو الصفراء، وليس الصفحة. "
            "النتيجة تُحفظ هنا وتُسجَّل في سجل محلي، وتظهر كإشارة: توافق القراءة أو تختلف عنها.",
            "If you agree, only the red or yellow cell's image is sent, not the page. "
            "The answer is kept here, logged locally, and shown as a sign: it agrees with the reading or not.",
        )
    )
    api_key = st.text_input(_t("مفتاح الواجهة", "API key"), type="password", key="vision_api_key")
    if st.button(_t("أوافق على إرسال صور هذه الخلايا فقط", "I agree to send these cell images only"), key="vision_consent_button"):
        result["vision_consent"] = True
        result["vision_key"] = api_key or os.environ.get("ANTHROPIC_API_KEY", "")
        st.session_state[_EXCEL_RESULT] = result
    if not result.get("vision_consent"):
        return
    key = str(result.get("vision_key") or os.environ.get("ANTHROPIC_API_KEY", "")).strip()
    if not key:
        st.error(_t("لا يوجد مفتاح، ولم يُرسل شيء.", "There is no key; nothing was sent."))
        return
    if result.get("vision_running"):
        st.info(_t("جاري قراءة الصور.", "Reading the images."))
        return
    if result.get("vision"):
        st.caption(_t(f"وصلت قراءة الرؤية لـ {len(result.get('vision') or {})} خلية.", f"The vision model read {len(result.get('vision') or {})} cells."))
        return
    result["vision_running"] = True

    def work() -> None:
        try:
            _run_vision_batch(result, list(items), key)
        except Exception as exc:
            result["vision_error"] = str(exc)
            result["vision_running"] = False

    threading.Thread(target=work, daemon=True).start()
    st.info(_t("جاري قراءة الصور.", "Reading the images."))


def _vision_line(result: dict, item: dict) -> None:
    readings = result.get("vision") or {}
    seen = blank_text(readings.get(f"{item['page']}|{item['plate']}|{item['field']}"))
    if not seen:
        return
    if seen == blank_text(item.get("value")):
        _big(_t("الرؤية توافق القراءة", "The vision model agrees with the reading"), 18)
    else:
        _big(_t("الرؤية تختلف عن القراءة: ", "The vision model reads it differently: ") + ui_text(seen), 18)


def _yellow_one(result: dict, items: list[dict]) -> None:
    """Unclear or empty text. The choices are on the card. There is no accept-all."""
    cursor = max(0, min(int(result.get("yellow_cursor") or 0), len(items) - 1))
    result["yellow_cursor"] = cursor
    item = items[cursor]
    label = _field_label(item["field"])
    shown = ui_text(item.get("value")) or _empty_word()
    _big(_t(f"مراجعة سريعة {ui_text(cursor + 1)} من {ui_text(len(items))}", f"Quick review {ui_text(cursor + 1)} of {ui_text(len(items))}"), 22)
    _big(_card_header(item), 28)
    if _images_ready(result):
        _prefetch_cards(result, items, cursor)
        image = _card_image(result, item)
        if image:
            st.image(image, width="stretch")
            if _row_guessed(result, item):
                st.caption(_t(f"مكان هذا الصف تقديري: ابحث في الصورة عن اللوحة {item.get('plate')}، والعمود المؤطّر هو العمود المطلوب.", f"This row's place is estimated: look for plate {item.get('plate')} in the picture; the framed column is the one asked about."))
    _big(_t(f"{label} المقروء: {shown}", f"{label} read: {shown}"), 26)
    _big(_shown(item.get("reason") or ""), 18)
    _vision_line(result, item)
    identity = f"{item['page']}|{item['plate']}|{item['field']}"
    for index, value in enumerate(_quick_picks(result, item)):
        if st.button(value, key=f"yellow_{identity}_{index}", width="stretch"):
            _finish_yellow(result, item, value)
    typed = st.text_input(_t("أو اكتب القيمة", "Or type the value"), key=f"yellow_type_{identity}")
    if st.button(_t("حفظ والانتقال", "Save and next"), key="yellow_save", width="stretch"):
        _finish_yellow(result, item, blank_text(typed))


def _finish_yellow(result: dict, item: dict, new_value: str) -> None:
    started = time.perf_counter()
    _remember_item_crop(result, item, blank_text(new_value) or blank_text(item.get("value")))
    identity = f"{item['page']}|{item['plate']}|{item['field']}"
    done = list(result.get("yellow_done") or [])
    if identity not in done:
        done.append(identity)
    result["yellow_done"] = done
    result["yellow_cursor"] = int(result.get("yellow_cursor") or 0) + 1
    written = []
    if blank_text(new_value) != blank_text(item.get("value")):
        written = _write_cells(result, [(item, new_value)])
    _mark_action(
        result,
        started,
        [(int(change["row_index"]), int(change["column"]), str(change["after"])) for change in written],
    )
    st.session_state[_EXCEL_RESULT] = result
    _rerun_review()


def _review_one(result: dict, items: list[dict]) -> None:
    """One cell. A wide row, a red box, and two large answers."""
    st.markdown(
        """
        <style>
        div[class*="st-key-red_"] button,
        div[class*="st-key-pick_"] button,
        div[class*="st-key-yellow_"] button {
          font-size: 22px;
          min-height: 3.2rem;
        }
        div[class*="st-key-type_"] input {font-size: 20px;}
        div[class*="st-key-cluster_"] button {
          white-space: nowrap;
          min-height: 2.6rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    cursor = max(0, min(int(result.get("red_cursor") or 0), len(items) - 1))
    result["red_cursor"] = cursor
    item = items[cursor]
    label = _field_label(item["field"])
    shown = ui_text(item.get("value")) or _empty_word()
    _big(_t(f"{ui_text(cursor + 1)} من {ui_text(len(items))}", f"{ui_text(cursor + 1)} of {ui_text(len(items))}"), 22)
    _big(_card_header(item), 28)
    if _images_ready(result):
        _prefetch_cards(result, items, cursor)
        image = _card_image(result, item)
        if image:
            st.image(image, width="stretch")
            if _row_guessed(result, item):
                st.caption(_t(f"مكان هذا الصف تقديري: ابحث في الصورة عن اللوحة {item.get('plate')}، والعمود المؤطّر هو العمود المطلوب.", f"This row's place is estimated: look for plate {item.get('plate')} in the picture; the framed column is the one asked about."))
    _big(_t(f"{label} المقروء: {shown}. صح؟", f"{label} read: {shown}. Right?"), 26)
    _big(_shown(item.get("reason") or ""), 18)
    _vision_line(result, item)
    identity = f"{item['page']}|{item['plate']}|{item['field']}"
    if result.get("red_asking") == identity:
        _big(_t("اختر القيمة الصحيحة", "Choose the right value"), 22)
        picks = _quick_picks(result, item)
        for index, value in enumerate(picks):
            if st.button(value, key=f"pick_{identity}_{index}", width="stretch"):
                _advance(result, item, value)
        typed = st.text_input(_t("اكتب القيمة", "Type the value"), key=f"type_{identity}")
        save_col, back_col = st.columns(2)
        with save_col:
            save = st.button(_t("حفظ", "Save"), type="primary", key="red_type_save", width="stretch")
        with back_col:
            back = st.button(_t("رجوع", "Back"), key="red_type_back", width="stretch")
        if save:
            _advance(result, item, blank_text(typed))
        if back:
            result["red_asking"] = ""
            st.session_state[_EXCEL_RESULT] = result
            _rerun_review()
        return
    yes_col, no_col = st.columns(2)
    with yes_col:
        yes = st.button(_t("✔ صح", "✔ Right"), key="red_yes", width="stretch")
    with no_col:
        no = st.button(_t("✘ غلط", "✘ Wrong"), key="red_no", width="stretch")
    if yes:
        _advance(result, item, None)
    if no:
        result["red_asking"] = identity
        st.session_state[_EXCEL_RESULT] = result
        _rerun_review()


def _follow_up(result: dict) -> None:
    pending = list(result.get("red_follow") or [])
    if not pending:
        return
    st.caption(_t("هذه الخلايا علّمتها خاطئة. اكتب القيمة الصحيحة، أو اترك الحقل فارغاً.", "You marked these cells wrong. Type the right value, or leave the field empty."))
    revision = int(result.get("revision") or 0)
    boxes = []
    for item in pending:
        label = _field_label(item["field"])
        key = f"red_fix_{item['page']}_{item['plate']}_{item['field']}_{revision}"
        boxes.append((item, key))
        st.text_input(_t(f"لوحة {item['plate']} · {label}", f"Plate {item['plate']} · {label}"), key=key)
    if st.button(_t("حفظ التصحيحات", "Save the corrections"), key="red_save_fixes"):
        started = time.perf_counter()
        changes = [(item, blank_text(st.session_state.get(key))) for item, key in boxes]
        written = _write_cells(result, changes)
        result["red_follow"] = []
        _mark_action(
            result,
            started,
            [(int(change["row_index"]), int(change["column"]), str(change["after"])) for change in written],
        )
        st.session_state[_EXCEL_RESULT] = result
        _rerun_review()


def _accepted_tiers(result: dict, tiers: dict[str, list[dict]]) -> None:
    """Accept-all stays on green and amber. Red has no such button."""
    green = list(tiers.get("green") or [])
    amber = list(tiers.get("amber") or [])
    sample = list(tiers.get("amber_sample") or [])
    if green and not result.get("green_done"):
        _big(_t(f"متفق عليه: {len(green)} خلية. بلا مراجعة.", f"Agreed: {len(green)} cells. No review needed."), 18)
        if st.button(_t("قبول كل المتفق عليه", "Accept everything agreed"), key="accept_green"):
            result["green_done"] = True
            st.session_state[_EXCEL_RESULT] = result
            _rerun_review()
    if result.get("amber_done"):
        _big(_t(f"مقبول: {len(amber)} خلية.", f"Acceptable: {len(amber)} cells."), 18)
        return
    _big(_t(f"مقبول: {len(amber)} خلية. عينة للمراجعة: {len(sample)}.", f"Acceptable: {len(amber)} cells. Sample to review: {len(sample)}."), 18)
    if amber and st.button(_t("قبول كل المقبول", "Accept everything acceptable"), key="accept_amber"):
        result["amber_done"] = True
        st.session_state[_EXCEL_RESULT] = result
        _rerun_review()
    if not sample:
        return
    with st.expander(_t("عينة العنبر", "Amber sample"), expanded=False):
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "الصفحة": int(item["page"]),
                        "اللوحة": item["plate"],
                        "الحقل": _field_label(item["field"]),
                        "القيمة": blank_text(item.get("value")) or _empty_word(),
                    }
                    for item in sample
                ]
            ),
            hide_index=True,
            width="stretch",
            column_config=_headings(pd.DataFrame(columns=["الصفحة", "اللوحة", "الحقل", "القيمة"])),
        )


def _item_identity(item: dict) -> str:
    return f"{item['page']}|{item['plate']}|{item['field']}"


def _ink_bank(result: dict, items: list[dict]) -> dict:
    """Ink maps for clustering, sliced from the cached pages."""
    bank = _page_bank(result)
    if bank is None or not bank.ready:
        return {}
    found = {}
    for item in items:
        if str(item.get("field") or "") not in {"color", "make", "date"}:
            continue
        page = int(item["page"])
        spans = (result.get("column_spans") or {}).get(str(page)) or {}
        image = cell_ink(bank, page, _row_y(result, item), str(item.get("field") or ""), spans, result.get("baselines") or {})
        if image is not None:
            found[(str(page), str(item.get("plate")), str(item.get("field")))] = image
    return found


_SESSION_DIR = Path(__file__).resolve().parent / ".review_sessions"
_CLUSTER_PAGE = 6


def _reviewer_name() -> str:
    try:
        return getpass.getuser() or "المراجع"
    except Exception:
        return "المراجع"


def _remember_audit(result: dict, page: object, plate: str, field: str, before: str, after: str) -> None:
    label = _FIELD_LABELS.get(field, field)
    result.setdefault("audit", []).append(
        audit_record(_reviewer_name(), page, plate, label or field, before, after)
    )


def _touch_edit(result: dict, reclassify: bool) -> None:
    """A cluster accept must not throw away the tier cache. Download still sees a new serial."""
    result["edit_serial"] = int(result.get("edit_serial") or 0) + 1
    result["dirty"] = True
    if reclassify:
        result["revision"] = int(result.get("revision") or 0) + 1
        result.pop("review_cache", None)


def _session_payload(result: dict) -> dict:
    return {
        "rows": result.get("rows") or [],
        "red_done": list(result.get("red_done") or []),
        "yellow_done": list(result.get("yellow_done") or []),
        "cluster_out": list(result.get("cluster_out") or []),
        "audit": list(result.get("audit") or []),
        "undo": list(result.get("undo") or []),
        "revision": int(result.get("revision") or 0),
        "edit_serial": int(result.get("edit_serial") or 0),
    }


def _save_review_session(result: dict) -> None:
    pdf = result.get("pdf")
    if not isinstance(pdf, (bytes, bytearray)) or not pdf:
        return
    try:
        save_review_session(_SESSION_DIR, bytes(pdf), _session_payload(result))
    except (OSError, TypeError, ValueError):
        return


def _restore_review_session(state: dict) -> bool:
    pdf = state.get("pdf")
    if not isinstance(pdf, (bytes, bytearray)) or not pdf:
        return False
    data = load_review_session(_SESSION_DIR, bytes(pdf))
    saved = data.get("rows") if isinstance(data, dict) else None
    if not isinstance(saved, list) or len(saved) != len(state.get("rows") or []):
        return False
    state["rows"] = saved
    state["red_done"] = list(data.get("red_done") or [])
    state["yellow_done"] = list(data.get("yellow_done") or [])
    state["cluster_out"] = list(data.get("cluster_out") or [])
    state["audit"] = list(data.get("audit") or [])
    state["undo"] = list(data.get("undo") or [])
    state["revision"] = int(data.get("revision") or 0)
    state["edit_serial"] = int(data.get("edit_serial") or 1)
    state["resumed"] = True
    state["dirty"] = True
    return True


def _cluster_stamp(result: dict) -> tuple:
    return (
        int(result.get("revision") or 0),
        tuple(result.get("cluster_out") or []),
        tuple(result.get("red_done") or []),
        tuple(result.get("yellow_done") or []),
    )


def _ensure_review_total(result: dict, tiers: dict) -> int:
    stored = int(result.get("review_total") or 0)
    if stored:
        return stored
    done = set(result.get("red_done") or []) | set(result.get("yellow_done") or [])
    total = len(tiers.get("red") or []) + len(tiers.get("yellow") or []) + len(done)
    result["review_total"] = total
    return total


def _rerun_cluster() -> None:
    st.session_state[_EXCEL_RESULT] = st.session_state.get(_EXCEL_RESULT)
    st.rerun(scope="fragment")


def _review_clusters(result: dict, items: list[dict]) -> list[dict]:
    """Group the queued crops once. Accepting a group updates this list in place."""
    queued = [item for item in items if str(item.get("field") or "") in {"color", "make", "date"}]
    stamp = _cluster_stamp(result)
    if result.get("cluster_stamp") == stamp and isinstance(result.get("cluster_cache"), list):
        return result["cluster_cache"]
    if not queued or not result.get("pdf"):
        result["cluster_cache"] = []
        result["cluster_stamp"] = stamp
        return []
    bank = _page_bank(result)
    if bank is None or not bank.ready:
        return []
    revision = int(result.get("revision") or 0)
    if result.get("crop_bank_revision") != revision or not isinstance(result.get("crop_bank"), dict):
        result["crop_bank"] = _ink_bank(result, queued)
        result["crop_bank_revision"] = revision
    held = set(result.get("cluster_out") or [])
    done = set(result.get("red_done") or []) | set(result.get("yellow_done") or [])
    visible = [
        item
        for item in queued
        if _item_identity(item) not in held and _item_identity(item) not in done
    ]
    clusters = cluster_review_items(visible, result.get("crop_bank") or {})
    result["cluster_cache"] = clusters
    result["cluster_stamp"] = stamp
    return clusters


def _drop_cluster(result: dict, cluster: dict, identities: set[str]) -> None:
    index = int(result.get("cluster_cursor") or 0)
    kept = []
    for item in result.get("cluster_cache") or []:
        if item.get("id") == cluster.get("id"):
            continue
        members = [member for member in item.get("members") or [] if _item_identity(member) not in identities]
        outliers = [member for member in item.get("outliers") or [] if _item_identity(member) not in identities]
        if len(members) < 2:
            continue
        kept.append({**item, "members": members, "outliers": outliers})
    result["cluster_cache"] = kept
    result["cluster_cursor"] = min(index, max(0, len(kept) - 1)) if kept else 0
    result["cluster_grid"] = 0
    result["cluster_zoom"] = ""
    result["cluster_stamp"] = _cluster_stamp(result)


def _perform_accept(result: dict, cluster: dict, label: str) -> None:
    """Write one reading across the group. Outliers stay as they were. No reclassify."""
    started = time.perf_counter()
    text = blank_text(label).replace("\u200e", "")
    chosen = "" if text in {_EMPTY, "empty"} else text
    members = [
        member
        for member in cluster.get("members") or []
        if _item_identity(member) not in set(result.get("cluster_out") or [])
    ]
    red_done = list(result.get("red_done") or [])
    yellow_done = list(result.get("yellow_done") or [])
    identities: list[str] = []
    pairs = []
    for member in members:
        identity = _item_identity(member)
        identities.append(identity)
        if member.get("tier") == "yellow":
            if identity not in yellow_done:
                yellow_done.append(identity)
        elif identity not in red_done:
            red_done.append(identity)
        current = blank_text(member.get("value")).replace("\u200e", "")
        if chosen != current:
            pairs.append((member, chosen))
    result["cluster_last"] = {
        "cluster": cluster,
        "index": int(result.get("cluster_cursor") or 0),
        "ids": list(identities),
    }
    result["red_done"] = red_done
    result["yellow_done"] = yellow_done
    written = _write_cells(result, pairs, reclassify=False, learn=False) if pairs else []
    _drop_cluster(result, cluster, set(identities))
    elapsed = int((time.perf_counter() - started) * 1000)
    _note_cluster_time(result, elapsed, len(identities))
    _mark_action(
        result,
        started,
        [(int(change["row_index"]), int(change["column"]), str(change["after"])) for change in written],
    )
    field_label = _field_label(str(cluster.get("field") or ""))
    result["cluster_notice"] = _t(f"✔ حُفظ {len(identities)} خلايا: {field_label} = {text or 'فارغة'} (تراجع)", f"✔ Saved {len(identities)} cells: {field_label} = {text or 'empty'} (undo)")
    result["cluster_notice_shown"] = False
    result["pending_undo"] = True
    result["cluster_scroll"] = True
    _save_review_session(result)


def _undo_cluster(result: dict) -> list[tuple[int, int, str]]:
    last = result.pop("cluster_last", None)
    restored = _undo_last(result, reclassify=False)
    identities = set(last.get("ids") or []) if isinstance(last, dict) else set()
    if identities:
        result["red_done"] = [item for item in result.get("red_done") or [] if item not in identities]
        result["yellow_done"] = [item for item in result.get("yellow_done") or [] if item not in identities]
    if isinstance(last, dict) and last.get("cluster"):
        cache = list(result.get("cluster_cache") or [])
        cache.insert(min(int(last.get("index") or 0), len(cache)), last["cluster"])
        result["cluster_cache"] = cache
        result["cluster_cursor"] = int(last.get("index") or 0)
        result["cluster_stamp"] = _cluster_stamp(result)
    else:
        result.pop("cluster_cache", None)
        result.pop("cluster_stamp", None)
    result["pending_undo"] = False
    result["cluster_notice"] = ""
    result["cluster_scroll"] = True
    _save_review_session(result)
    return restored


def _note_cluster_time(result: dict, elapsed_ms: int, cells: int) -> None:
    bucket = [int(item) for item in (result.get("cluster_action_ms") or [])]
    bucket.append(int(elapsed_ms))
    result["cluster_action_ms"] = bucket[-12:]
    if cells <= 0:
        return
    per = [float(item) for item in (result.get("cell_ms") or [])]
    per.append(elapsed_ms / cells)
    result["cell_ms"] = per[-12:]
    result["ms_per_cell"] = sum(result["cell_ms"]) / len(result["cell_ms"])


def _cluster_is_slow(result: dict) -> bool:
    samples = [int(item) for item in (result.get("cluster_action_ms") or [])]
    return bool(samples) and (sum(samples) / len(samples)) >= 300


def _eta_seconds(result: dict, cells: int) -> int:
    per = float(result.get("ms_per_cell") or 0)
    if per <= 0:
        samples = [int(item) for item in (result.get("cluster_action_ms") or [])]
        per = (sum(samples) / len(samples)) if samples else 400
        return max(1, int(round(per / 1000)))
    return max(1, int(round(per * max(cells, 1) / 1000)))


def _queue_accept(result: dict, cluster: dict, label: str) -> None:
    cells = len(cluster.get("members") or [])
    if _cluster_is_slow(result):
        result["ui_locked"] = True
        result["ui_job"] = {
            "action": "accept",
            "cluster_id": cluster.get("id"),
            "label": label,
            "cells": cells,
            "go": False,
        }
        st.session_state[_EXCEL_RESULT] = result
        _rerun_cluster()
    _perform_accept(result, cluster, label)
    st.session_state[_EXCEL_RESULT] = result
    _rerun_cluster()


def _word_image(result: dict, item: dict) -> bytes:
    """The colour or make word only, at 4×. Repeat views read the bytes already sliced."""
    cache = result.setdefault("word_png", {})
    key = _item_identity(item)
    cached = cache.get(key)
    if isinstance(cached, (bytes, bytearray)) and cached:
        return bytes(cached)
    bank = _page_bank(result)
    if bank is None or not bank.ready:
        return b""
    page = int(item["page"])
    spans = (result.get("column_spans") or {}).get(str(page)) or {}
    png = cell_png(
        bank,
        page,
        _row_y(result, item),
        str(item.get("field") or ""),
        spans,
        result.get("baselines") or {},
        scale=4,
    )
    if png:
        if len(cache) > 80:
            cache.clear()
        cache[key] = png
    return png or b""


def _eject_from_cluster(result: dict, cluster: dict, identity: str) -> None:
    held = list(result.get("cluster_out") or [])
    if identity not in held:
        held.append(identity)
    result["cluster_out"] = held
    kept = []
    for item in result.get("cluster_cache") or []:
        if item.get("id") != cluster.get("id"):
            kept.append(item)
            continue
        members = [member for member in item.get("members") or [] if _item_identity(member) != identity]
        outliers = [member for member in item.get("outliers") or [] if _item_identity(member) != identity]
        if len(members) >= 2:
            kept.append({**item, "members": members, "outliers": outliers})
    result["cluster_cache"] = kept
    if kept:
        result["cluster_cursor"] = min(int(result.get("cluster_cursor") or 0), len(kept) - 1)
    result["cluster_stamp"] = _cluster_stamp(result)
    _save_review_session(result)


def _mark_scanned(result: dict, cluster: dict, display_len: int, offset: int) -> bool:
    seen = list(result.get("cluster_seen") or [])
    if cluster.get("id") in seen:
        return True
    if offset + _CLUSTER_PAGE >= display_len:
        seen.append(cluster.get("id"))
        result["cluster_seen"] = seen
        return True
    return False


def _scroll_to_cluster() -> None:
    script = """
        <script>
        const node = window.parent.document.getElementById("cluster-top");
        if (node) { node.scrollIntoView({block: "start"}); }
        </script>
        """
    # st.iframe replaces st.components.v1.html in newer Streamlit releases.
    if hasattr(st, "iframe"):
        st.iframe(script, height=1)
    else:
        st.components.v1.html(script, height=0)


def _cluster_across(field: str, count: int) -> int:
    """Dates are a long line, so each one gets the full row. Other cells share a row of three."""
    if count <= 1 or field == "date":
        return 1
    return min(3, count)


def _trim_crop(png: bytes) -> bytes:
    """Drop the blank margin and scale the ink up so a date line stays readable."""
    if not png:
        return b""
    from PIL import Image

    image = Image.open(BytesIO(png)).convert("RGB")
    try:
        mask = image.convert("L").point(lambda value: 255 if value < 215 else 0)
        box = mask.getbbox()
        if not box:
            return png
        pad = 14
        left = max(0, box[0] - pad)
        top = max(0, box[1] - pad)
        right = min(image.width, box[2] + pad)
        bottom = min(image.height, box[3] + pad)
        chip = image.crop((left, top, right, bottom))
        if chip.height < 96:
            factor = 96 / max(chip.height, 1)
            chip = chip.resize((max(1, int(chip.width * factor)), 96), Image.Resampling.LANCZOS)
        output = BytesIO()
        chip.save(output, format="PNG")
        return output.getvalue()
    finally:
        image.close()


def _show_crop(png: bytes, height: int) -> None:
    encoded = base64.b64encode(png).decode("ascii")
    st.markdown(
        (
            '<div style="overflow-x:auto; border:1px solid #e5e7eb; border-radius:12px; '
            'padding:12px 14px; background:#ffffff;">'
            f'<img alt="خلية" src="data:image/png;base64,{encoded}" '
            f'style="height:{int(height)}px; width:auto; max-width:none; display:block;" />'
            "</div>"
        ),
        unsafe_allow_html=True,
    )


def _paint_cluster(result: dict) -> None:
    """The group on screen. Only this fragment runs again after an accept."""
    st.markdown('<div id="cluster-top"></div>', unsafe_allow_html=True)
    if result.pop("cluster_scroll", None):
        _scroll_to_cluster()
    notice = str(result.get("cluster_notice") or "")
    if notice and not result.get("cluster_notice_shown"):
        st.toast(notice)
        result["cluster_notice_shown"] = True
    tiers = _tiers(result)
    done_ids = set(result.get("red_done") or []) | set(result.get("yellow_done") or [])
    total = _ensure_review_total(result, tiers)
    st.markdown(
        """
        <style>
        .review-progress {position: sticky; top: 0; z-index: 100; background: #ffffff; padding: 0.35rem 0;}
        </style>
        """,
        unsafe_allow_html=True,
    )
    header = progress_text(len(done_ids), total, float(result.get("ms_per_cell") or 0))
    st.markdown(f'<div class="review-progress"><strong>{html.escape(_shown(header))}</strong></div>', unsafe_allow_html=True)
    if result.get("pending_undo") and st.button(_t("تراجع", "Undo"), key="cluster_undo"):
        _undo_cluster(result)
        st.session_state[_EXCEL_RESULT] = result
        _rerun_cluster()
    clusters = list(result.get("cluster_cache") or [])
    covered = {
        _item_identity(member)
        for cluster in clusters
        for member in cluster.get("members") or []
    }
    open_red = [item for item in tiers.get("red") or [] if _item_identity(item) not in covered]
    red_rows = len({(item["page"], item["plate"]) for item in open_red})
    _big(_t(f"أحمر بعد التجميع: {ui_text(len(open_red))} خلية في {ui_text(red_rows)} صف.", f"Red after grouping: {ui_text(len(open_red))} cells in {ui_text(red_rows)} rows."), 20)
    if not clusters:
        return
    _big(_t(f"مجموعات متشابهة: {ui_text(len(clusters))}. كل مجموعة سؤال واحد.", f"Similar groups: {ui_text(len(clusters))}. Each group is one question."), 20)
    cursor = max(0, min(int(result.get("cluster_cursor") or 0), len(clusters) - 1))
    result["cluster_cursor"] = cursor
    cluster = clusters[cursor]
    label = str(cluster.get("label") or "فارغة")
    field_label = _field_label(cluster["field"])
    members = list(cluster.get("members") or [])
    outliers = list(cluster.get("outliers") or [])
    display = outliers + members
    offset = max(0, int(result.get("cluster_grid") or 0))
    if display and offset >= len(display):
        offset = 0
        result["cluster_grid"] = 0
    scanned = _mark_scanned(result, cluster, len(display), offset)
    decision = cluster_decision(cluster, set(result.get("cluster_out") or []), scanned)
    _big(_t(f"مجموعة {ui_text(cursor + 1)} من {ui_text(len(clusters))}", f"Group {ui_text(cursor + 1)} of {ui_text(len(clusters))}"), 22)
    _big(_t(f"{field_label}: هذه كلها: {ui_text(label)}؟", f"{field_label}: are these all {ui_text(_shown(label))}?"), 28)
    single_page = len(cluster.get("pages") or [cluster["page"]]) <= 1
    _big(
        _t(
            f"{ui_text(decision['count'])} خلية بنفس القراءة، "
            + (f"صفحة {ui_text(cluster['page'])}." if single_page
               else "الصفحات " + "، ".join(ui_text(p) for p in cluster.get("pages") or []) + "."),
            f"{ui_text(decision['count'])} cells with the same reading, "
            + (f"page {ui_text(cluster['page'])}." if single_page
               else "pages " + ", ".join(ui_text(p) for p in cluster.get("pages") or []) + "."),
        ),
        18,
    )
    if outliers:
        _big(_t(f"{ui_text(len(outliers))} خلية بقراءة مختلفة في أول الصف. القبول لا يكتبها.", f"{ui_text(len(outliers))} cells read differently are first in the row. Accepting does not write them."), 18)
    if not _images_ready(result):
        st.info(_t("جاري تجهيز صور الخلايا", "Preparing the cell images"))
        return
    window = display[offset : offset + _CLUSTER_PAGE]
    enlarged = str(result.get("cluster_zoom") or "")
    across = _cluster_across(str(cluster.get("field") or ""), len(window))
    for start in range(0, len(window), across):
        row = window[start : start + across]
        slots = st.columns(len(row))
        for slot, member in enumerate(row):
            with slots[slot]:
                identity = _item_identity(member)
                reading = blank_text(member.get("value")) or _empty_word()
                odd = any(_item_identity(item) == identity for item in outliers)
                st.caption(_t(f"مختلفة: {reading} · {member.get('plate')}", f"Different: {reading} · {member.get('plate')}") if odd else str(member.get("plate") or ""))
                image = _trim_crop(_word_image(result, member))
                if image:
                    _show_crop(image, 168 if enlarged == identity else 96)
                eject_col, zoom_col = st.columns(2)
                with eject_col:
                    if st.button(_t("إخراج", "Take out"), key=f"cluster_out_{cluster['id']}_{identity}", width="stretch"):
                        _eject_from_cluster(result, cluster, identity)
                        st.session_state[_EXCEL_RESULT] = result
                        _rerun_cluster()
                with zoom_col:
                    if st.button(_t("تكبير", "Zoom"), key=f"cluster_zoom_{cluster['id']}_{identity}", width="stretch"):
                        result["cluster_zoom"] = "" if enlarged == identity else identity
                        st.session_state[_EXCEL_RESULT] = result
                        _rerun_cluster()
    if len(display) > _CLUSTER_PAGE:
        back_col, next_col = st.columns(2)
        with back_col:
            if offset and st.button(_t("السابق", "Previous"), key=f"cluster_prev_{cluster['id']}", width="stretch"):
                result["cluster_grid"] = max(0, offset - _CLUSTER_PAGE)
                st.session_state[_EXCEL_RESULT] = result
                _rerun_cluster()
        with next_col:
            if offset + _CLUSTER_PAGE < len(display) and st.button(_t("التالي", "Next"), key=f"cluster_next_{cluster['id']}", width="stretch"):
                result["cluster_grid"] = offset + _CLUSTER_PAGE
                st.session_state[_EXCEL_RESULT] = result
                _rerun_cluster()
    if not decision["ready"]:
        st.caption(_t("أخرج الخلايا المختلفة، أو اعرض آخر الصفحة، قبل الحفظ.", "Take out the different cells, or show the rest of the page, before saving."))
    if st.button(_shown(decision["label"]), key=f"cluster_yes_{cluster['id']}", width="stretch", disabled=not decision["ready"]):
        _queue_accept(result, cluster, label)
    picks = _cluster_picks(result, cluster, label)
    if picks:
        st.caption(_t("أو كلها قيمة أخرى:", "Or they are all another value:"))
        slots = st.columns(len(picks))
        for slot, value in zip(slots, picks):
            with slot:
                if st.button(value, key=f"cluster_pick_{cluster['id']}_{value}", width="stretch", disabled=not decision["ready"]):
                    _queue_accept(result, cluster, value)
    typed = st.text_input(_t("أو قيمة واحدة للخلايا بنفس القراءة", "Or one value for the cells with this reading"), key=f"cluster_type_{cluster['id']}")
    typed_ready = bool(decision["ready"] and blank_text(typed))
    if st.button(
        _t("تطبيق القيمة المكتوبة على هذه القراءة", "Apply the typed value to this reading"),
        key=f"cluster_apply_{cluster['id']}",
        width="stretch",
        disabled=not typed_ready,
    ):
        _queue_accept(result, cluster, blank_text(typed))


def _cluster_picks(result: dict, cluster: dict, label: str, limit: int = 4) -> list[str]:
    """
    One-click values for a whole group: the readings of its look-alike
    cells first (a group read as empty whose crops say صدفي), then the
    column's most common values.
    """
    field = str(cluster.get("field") or "")
    seen = {blank_text(label).replace("\u200e", "") or "فارغة"}
    picks: list[str] = []
    for member in cluster.get("outliers") or []:
        value = blank_text(member.get("value")).replace("\u200e", "")
        if value and value not in seen and not re.search(r"[!?؟]", value):
            seen.add(value)
            picks.append(value)
    columns = list(result.get("columns") or [])
    index = _vehicle_field_at(columns).get(field)
    if index is not None:
        counts: dict[str, int] = {}
        for row in result.get("rows") or []:
            value = blank_text(row[index] if index < len(row) else "")
            if value:
                counts[value] = counts.get(value, 0) + 1
        for value, _count in sorted(counts.items(), key=lambda pair: -pair[1]):
            if value not in seen:
                seen.add(value)
                picks.append(value)
            if len(picks) >= limit:
                break
    return picks[:limit]


def _run_cluster_job(result: dict, job: dict) -> None:
    cluster = next(
        (item for item in result.get("cluster_cache") or [] if item.get("id") == job.get("cluster_id")),
        None,
    )
    if cluster is None:
        return
    _perform_accept(result, cluster, str(job.get("label") or cluster.get("label") or ""))


@st.fragment
def _cluster_board() -> None:
    result = st.session_state.get(_EXCEL_RESULT)
    if not isinstance(result, dict):
        return
    job = result.get("ui_job")
    if result.get("ui_locked") and isinstance(job, dict) and not job.get("go"):
        job["go"] = True
        result["ui_job"] = job
        st.markdown(
            "<style>div[data-testid='stButton'] button {pointer-events:none; opacity:0.45}</style>",
            unsafe_allow_html=True,
        )
        seconds = _eta_seconds(result, int(job.get("cells") or 1))
        st.warning(_t(f"جاري الحفظ… (حوالي {ui_text(seconds)} ثانية)", f"Saving… (about {ui_text(seconds)} s)"))
        st.session_state[_EXCEL_RESULT] = result
        st.rerun(scope="fragment")
    if isinstance(job, dict) and job.get("go"):
        result.pop("ui_job", None)
        result["ui_locked"] = False
        _run_cluster_job(result, job)
        st.session_state[_EXCEL_RESULT] = result
    _paint_cluster(result)


def _start_report(result: dict, tiers: dict) -> None:
    """Text or scan, difficulty, how many cells to review, and whether the columns were named."""
    kinds = list(result.get("page_kinds") or [])
    if not kinds and result.get("pdf"):
        kinds = describe_pages(result.get("pdf") or b"")
        result["page_kinds"] = kinds
    warning = str(result.get("column_warning") or "")
    missing = ("تعذر" in warning) or ("لا تعني" in warning)
    text_pages = sum(1 for item in kinds if item.get("kind") == "طبقة نص")
    scan_pages = sum(1 for item in kinds if item.get("kind") == "مسح")
    weak_pages = sum(1 for item in kinds if item.get("kind") == "نص غير مقروء")
    total = _ensure_review_total(result, tiers)
    score = difficulty_score(kinds, missing) if kinds else 0
    columns = _t("الأعمدة غير معروفة", "The columns are not recognised") if missing else _t("الأعمدة معروفة", "The columns are recognised")
    line = _t(
        f"تقرير البداية: {text_pages} صفحة بطبقة نص، {scan_pages} صفحة مسح، {weak_pages} صفحة نص غير مقروء. "
        f"الصعوبة {score}. المتوقع مراجعته {total} خلية. {columns}.",
        f"Start report: {text_pages} text-layer pages, {scan_pages} scanned pages, {weak_pages} unreadable-text pages. "
        f"Difficulty {score}. Expected to review: {total} cells. {columns}.",
    )
    if result.get("resumed"):
        line += _t(" تم استئناف جلسة المراجعة.", " Review session resumed.")
    if missing:
        st.error(line + _t(" لا تراجع الخلايا قبل تصحيح الأعمدة. قائمة فارغة لا تعني أن الملف سليم. ", " Do not review cells before the columns are fixed. An empty list does not mean the file is right. ") + _shown(warning))
    else:
        st.info(line)
    if kinds:
        st.caption(" · ".join(_t(f"صفحة {item['page']}: {item['kind']}", f"Page {item['page']}: {_shown(item['kind'])}") for item in kinds))


def _rerun_review() -> None:
    """
    Redraw after an answer. Inside the review, only the review is drawn
    again, not the whole page (the header, the upload, the Word tab).
    """
    if st.session_state.get("_in_review"):
        try:
            st.rerun(scope="fragment")
        except st.errors.StreamlitAPIException:
            pass  # this run is the whole page (not a fragment rerun)
    st.rerun()


@st.fragment
def _excel_review_area() -> None:
    result = st.session_state.get(_EXCEL_RESULT)
    if not isinstance(result, dict):
        return
    st.session_state["_in_review"] = True
    try:
        _excel_workspace(result)
    finally:
        st.session_state["_in_review"] = False


def _excel_workspace(result: dict) -> None:
    """Upload is above this. Red cells are a contact sheet. Green and amber can be accepted together."""
    if result.get("done_note"):
        st.success(str(result.pop("done_note")))
        st.session_state[_EXCEL_RESULT] = result
    if result.get("bulk_wait"):
        recent = [int(item) for item in (result.get("action_ms") or [])]
        average = int(sum(recent) / len(recent)) if recent else 1000
        seconds = max(1, round(average / 1000))
        st.info(_t(f"جاري الحفظ… (حوالي {ui_text(seconds)} ثانية)", f"Saving… (about {ui_text(seconds)} s)"))
        st.progress(0.35)
        result["bulk_wait"] = False
        st.session_state[_EXCEL_RESULT] = result
        _rerun_review()
    tiers = _tiers(result)
    items = list(tiers["red"])
    facts = banner_facts(list(result.get("validation") or []), len(items))
    if facts["count_ok"]:
        st.success(_shown(facts["count_line"]))
    else:
        st.warning(_shown(facts["count_line"]))
    status = queue_status(facts["issue_count"], str(result.get("column_warning") or ""))
    if "تعذر" in status or "لا تعني" in status:
        st.error(_shown(status))
    elif status.startswith("✅"):
        st.success(_shown(status))
    else:
        st.warning(_shown(status))
    visual_note = str(tiers.get("visual_note") or "")
    if visual_note:
        st.warning(_shown(visual_note) + _t(" — تُستخدم مكتبة الأشكال المؤكدة كمرجع.", " — the library of confirmed shapes is used as the reference."))
    _start_report(result, tiers)
    for page in facts["pages"]:
        st.write(_shown(page["line"]))
        if st.button(_t(f"راجع صفحة {page['page']}", f"Review page {page['page']}"), key=f"goto_page_{page['page']}"):
            result["red_cursor"] = 0
            result["red_asking"] = ""
            for index, item in enumerate(items):
                if int(item["page"]) == int(page["page"]):
                    result["red_cursor"] = index
                    break
            st.session_state[_EXCEL_RESULT] = result
            _rerun_review()
    _accepted_tiers(result, tiers)
    _follow_up(result)
    yellow = list(tiers.get("yellow") or [])
    review_items = list(items) + yellow
    if any(str(item.get("field") or "") in {"color", "make", "date"} for item in review_items) and not result.get("crop_bank"):
        with st.spinner(_t("تجميع الخلايا المتشابهة", "Grouping similar cells")):
            _review_clusters(result, review_items)
    else:
        _review_clusters(result, review_items)
    _cluster_board()
    covered = {
        _item_identity(member)
        for cluster in (result.get("cluster_cache") or [])
        for member in cluster.get("members") or []
    }
    red_cards = [item for item in items if _item_identity(item) not in covered]
    yellow_cards = [item for item in yellow if _item_identity(item) not in covered]
    if red_cards:
        _review_one(result, red_cards)
    if yellow_cards:
        rows = len({(item["page"], item["plate"]) for item in yellow_cards})
        _big(_t(f"أصفر بعد التجميع: {len(yellow_cards)} خلية في {rows} صف. قراءة غير واضحة أو فارغة.", f"Yellow after grouping: {len(yellow_cards)} cells in {rows} rows. Unclear or empty readings."), 20)
        _yellow_one(result, yellow_cards)
    if result.get("undo") and st.button(_t("تراجع عن آخر تعديل", "Undo the last change"), key="excel_undo"):
        started = time.perf_counter()
        restored = _undo_cluster(result) if result.get("pending_undo") else _undo_last(result)
        _mark_action(result, started, restored)
        st.session_state[_EXCEL_RESULT] = result
        st.toast(_t(f"أُلغي تعديل {len(restored)} خلية خلال {result['last_ms']} مللي ثانية", f"Undid {len(restored)} cells in {result['last_ms']} ms"))
        _rerun_review()
    _download_excel(result)
    if result.get("last_ms") is not None:
        st.caption(_t(f"آخر إجراء: {int(result['last_ms'])} مللي ثانية", f"Last action: {int(result['last_ms'])} ms"))
    _bulk_panel(result, items)
    _advanced_excel(result, list(items) + list(tiers.get("yellow") or []))


def _review_card(result: dict, items: list[dict], cursor: int) -> None:
    item = items[cursor]
    label = _field_label(item["field"])
    st.caption(_t(f"{cursor + 1} من {len(items)}", f"{cursor + 1} of {len(items)}"))
    plate = item["plate"] or _t("بدون لوحة", "no plate")
    st.markdown(_t(f"**لوحة {plate} — صفحة {item['page']} — {label}**", f"**Plate {plate} — page {item['page']} — {label}**"))
    st.caption(item["reason"])
    _prefetch_crop(result, items, cursor)
    image = _review_image(result, int(item["page"]), str(item["plate"]), str(item["field"]))
    if image:
        st.image(image, width="stretch")
    else:
        st.caption(_t("لا تتوفر صورة لهذا الصف. القيمة الحالية ظاهرة أدناه.", "No image for this row. The current value is shown below."))
    current = blank_text(item.get("value"))
    st.caption(_t("القيمة الحالية: ", "Current value: ") + (current if current else "فارغة"))
    field_key = f"review_text_{item['row_index']}_{item['field']}_{result.get('revision', 0)}"
    reasons = list(item.get("suggestion_reasons") or [])
    paired = [
        (blank_text(value), reasons[index] if index < len(reasons) else "")
        for index, value in enumerate(item.get("suggestions") or [])
        if blank_text(value)
    ]
    clips = [(value, reason) for value, reason in paired if suggestion_kind(reason) == "clip"]
    neighbours = [(value, reason) for value, reason in paired if suggestion_kind(reason) == "neighbour"]
    others = [
        (value, reason)
        for value, reason in paired
        if suggestion_kind(reason) not in {"clip", "neighbour"}
    ]
    if item.get("track") == "exception":
        st.caption(_t("استثناء. لا يُقبل مع الدفعة. الصورة هي صف هذه اللوحة.", "Exception. Not accepted in a batch. The image is this plate's row."))
    elif clips and item.get("track") == "safe":
        st.caption(_t("قراءتان متفقتان. يمكن قبولها من زر القراءات الآمنة.", "Two readings agree. It can be accepted with the safe readings button."))
    if clips and item.get("track") != "exception":
        if item.get("track") != "safe":
            st.caption(_t("قراءة واحدة. لا تُقبل إلا من هذا الصف.", "One reading. Accepted only from this row."))
        buttons = st.columns(len(clips))
        for index, (suggestion, reason) in enumerate(clips):
            with buttons[index]:
                if st.button(suggestion, key=f"suggest_{field_key}_clip_{index}", width="stretch"):
                    st.session_state[field_key] = suggestion
                    _rerun_review()
                if reason:
                    st.caption(reason)
    if neighbours:
        st.caption(_t("جوار نفس الصفحة. لا يُقبل إلا من هذا الصف.", "Neighbours on the same page. Accepted only from this row."))
        buttons = st.columns(len(neighbours))
        for index, (suggestion, reason) in enumerate(neighbours):
            with buttons[index]:
                if st.button(suggestion, key=f"suggest_{field_key}_near_{index}", width="stretch"):
                    st.session_state[field_key] = suggestion
                    _rerun_review()
                if reason:
                    st.caption(reason)
    if others:
        buttons = st.columns(len(others))
        for index, (suggestion, reason) in enumerate(others):
            with buttons[index]:
                if st.button(suggestion, key=f"suggest_{field_key}_other_{index}", width="stretch"):
                    st.session_state[field_key] = suggestion
                    _rerun_review()
                if reason:
                    st.caption(reason)
    typed = st.text_input(_t("أو اكتب القيمة", "Or type the value"), key=field_key)
    save_col, skip_col, close_col = st.columns(3)
    with save_col:
        save = st.button(_t("حفظ والتالي", "Save and next"), type="primary", key="excel_save_next", width="stretch")
    with skip_col:
        skip = st.button(_t("تخطي", "Skip"), key="excel_skip", width="stretch")
    with close_col:
        close = st.button(_t("إغلاق المراجعة", "Close the review"), key="excel_close_review", width="stretch")
    if save:
        started = time.perf_counter()
        chosen = blank_text(typed)
        if not chosen:
            st.warning(_t("اختر اقتراحاً أو اكتب قيمة. التخطي يترك الخلية كما هي.", "Choose a suggestion or type a value. Skip leaves the cell as it is."))
        else:
            current_key = (int(item["row_index"]), str(item["field"]))
            written = _write_cells(result, [(item, chosen)], reclassify=True)
            fresh = _issues(result)
            keys = [(int(entry["row_index"]), str(entry["field"])) for entry in fresh]
            if current_key in keys:
                result["review_cursor"] = min(keys.index(current_key) + 1, max(len(fresh) - 1, 0))
            else:
                result["review_cursor"] = min(cursor, max(len(fresh) - 1, 0))
            _mark_action(result, started, [(int(change["row_index"]), int(change["column"]), str(change["after"])) for change in written])
            st.session_state[_EXCEL_RESULT] = result
            _rerun_review()
    if skip:
        started = time.perf_counter()
        if cursor >= len(items) - 1:
            result["review_open"] = False
            result["review_cursor"] = 0
        else:
            result["review_cursor"] = cursor + 1
        _mark_action(result, started)
        st.session_state[_EXCEL_RESULT] = result
        _rerun_review()
    if close:
        result["review_open"] = False
        st.session_state[_EXCEL_RESULT] = result
        _rerun_review()


def _bulk_panel(result: dict, items: list[dict]) -> None:
    """Several cells can take one value, after the affected rows are shown."""
    if not items:
        return
    with st.expander(_t("تعديل عدة صفوف", "Edit several rows"), expanded=False):
        st.caption(_t("حدّد الصفوف، اكتب قيمة واحدة، ثم أكّد بعد ظهور القائمة.", "Select the rows, type one value, then confirm once the list shows."))
        records = [
            {
                "الصفحة": int(item["page"]),
                "اللوحة": item["plate"],
                "الحقل": _field_label(item["field"]),
                "القيمة": blank_text(item.get("value")),
                "السبب": _shown(item["reason"]),
            }
            for item in items
        ]
        frame = pd.DataFrame(records).fillna("").astype(str)
        frame.insert(0, "تحديد", False)
        edited = st.data_editor(
            frame,
            hide_index=True,
            width="stretch",
            height=280,
            num_rows="fixed",
            column_config=_headings(frame, {
                "تحديد": st.column_config.CheckboxColumn(_t("تحديد", "Select")),
                "القيمة": st.column_config.TextColumn(_t("القيمة", "Value"), disabled=True),
            }),
            key=f"bulk_editor_{result.get('revision', 0)}",
        )
        new_value = st.text_input(_t("القيمة لكل الصفوف المحددة", "Value for every selected row"), key=f"bulk_value_{result.get('revision', 0)}")
        if st.button(_t("عرض الصفوف المحددة", "Show the selected rows"), key="bulk_preview"):
            chosen = []
            flags = edited["تحديد"].tolist() if edited is not None and "تحديد" in edited.columns else []
            for flag, item in zip(flags, items):
                if flag is True or str(flag).strip().lower() in {"true", "1", "yes"}:
                    chosen.append(item)
            if not chosen or not blank_text(new_value):
                st.warning(_t("حدّد صفاً واحداً على الأقل واكتب القيمة.", "Select at least one row and type the value."))
            else:
                result["bulk_pending"] = [
                    {
                        "row_index": item["row_index"],
                        "page": item["page"],
                        "plate": item["plate"],
                        "field": item["field"],
                        "index": item["index"],
                        "y": item.get("y") or 0,
                        "before": blank_text(item.get("value")),
                        "after": blank_text(new_value),
                    }
                    for item in chosen
                ]
                result["bulk_wait"] = True
                st.session_state[_EXCEL_RESULT] = result
                _rerun_review()
        pending = list(result.get("bulk_pending") or [])
        if pending:
            preview = pd.DataFrame(
                [
                    {
                        "الصفحة": item["page"],
                        "اللوحة": item["plate"],
                        "الحقل": _field_label(item["field"]),
                        "قبل": blank_text(item["before"]),
                        "بعد": blank_text(item["after"]),
                    }
                    for item in pending
                ]
            ).fillna("").astype(str)
            st.caption(_t(f"تعديل {ui_text(len(pending))} خلية. كل خلية بصورتها.", f"Changing {ui_text(len(pending))} cells. Each cell with its picture."))
            with st.container(height=560):
                for item in pending:
                    _big(_card_header(item), 20)
                    image = _card_image(result, item)
                    if image:
                        st.image(image, width="stretch")
                    st.caption(f"{ui_text(item.get('before')) or _empty_word()} {_t('←', '→')} {ui_text(item.get('after'))}")
            yes_col, no_col, undo_col = st.columns(3)
            with yes_col:
                confirm = st.button(_t("تأكيد التعديل", "Confirm the change"), type="primary", key="bulk_confirm", width="stretch")
            with no_col:
                cancel = st.button(_t("إلغاء", "Cancel"), key="bulk_cancel", width="stretch")
            if confirm:
                started = time.perf_counter()
                written = _write_cells(
                    result,
                    [(item, item["after"]) for item in pending],
                    reclassify=True,
                )
                result["bulk_pending"] = []
                _mark_action(result, started, [(int(change["row_index"]), int(change["column"]), str(change["after"])) for change in written])
                st.session_state[_EXCEL_RESULT] = result
                _rerun_review()
            if cancel:
                result["bulk_pending"] = []
                st.session_state[_EXCEL_RESULT] = result
                _rerun_review()
            with undo_col:
                if result.get("undo") and st.button(_t("تراجع", "Undo"), key="bulk_undo", width="stretch"):
                    _undo_last(result)
                    result["bulk_pending"] = []
                    st.session_state[_EXCEL_RESULT] = result
                    _rerun_review()


def _workbook_snapshot(result: dict) -> dict:
    """A copy the background build can read while the screen keeps editing."""
    return {
        "columns": list(result.get("columns") or []),
        "rows": [list(row) for row in result.get("rows") or []],
        "page_numbers": list(result.get("page_numbers") or []),
        "kind": result.get("kind") or "",
        "figures": result.get("figures"),
        "strict": bool(result.get("strict", True)),
        "direction": str(result.get("direction") or "auto"),
        "provenance": dict(result.get("provenance") or {}),
        "suggestions": dict(result.get("suggestions") or {}),
        "raw_readings": dict(result.get("raw_readings") or {}),
        "stated_total": result.get("stated_total"),
        "printed_groups": dict(result.get("printed_groups") or {}),
        "detected_pages": dict(result.get("detected_pages") or {}),
        "name": result.get("name") or "tables.xlsx",
        "developer": bool(result.get("developer")),
        "audit": [dict(item) for item in (result.get("audit") or []) if isinstance(item, dict)],
    }


def _prepare_download(result: dict) -> None:
    """Build the workbook from the table as it is now, including a fresh validation sheet."""
    started = time.perf_counter()
    result["validation"] = validate_register(
        list(result.get("columns") or []),
        list(result.get("rows") or []),
        list(result.get("page_numbers") or []),
        result.get("stated_total"),
        result.get("printed_groups") or {},
        result.get("detected_pages") or {},
    )
    validated = time.perf_counter()
    result["bytes"] = _rebuild_excel_bytes(result)
    built = time.perf_counter()
    result["dirty"] = False
    result["built_revision"] = int(result.get("revision") or 0)
    result["last_ms"] = int((built - started) * 1000)
    timings = list(result.get("timings") or [])
    timings.append({"name": "validation_after_review", "seconds": round(validated - started, 3)})
    timings.append({"name": "build_excel", "seconds": round(built - validated, 3)})
    result["timings"] = timings


def _download_excel(result: dict) -> None:
    """
    One download button. The workbook is built when it is pressed, from the
    table as it is then: a correction costs nothing but the change itself.
    """
    snapshot_key = (int(result.get("revision") or 0), int(result.get("edit_serial") or 0), bool(result.get("developer")))

    # The download runs on its own thread, where the page's session state is
    # not there: the built file is kept in a plain dict this closure holds.
    if len(_EXCEL_BUILT) > 8 and id(result) not in _EXCEL_BUILT:
        _EXCEL_BUILT.clear()
    built = _EXCEL_BUILT.setdefault(id(result), {})

    def build() -> bytes:
        if built.get("key") == snapshot_key and built.get("bytes"):
            return built["bytes"]
        snapshot = _workbook_snapshot(result)
        snapshot["validation"] = validate_register(
            snapshot["columns"],
            snapshot["rows"],
            snapshot["page_numbers"],
            snapshot["stated_total"],
            snapshot["printed_groups"],
            snapshot["detected_pages"],
        )
        data = _rebuild_excel_bytes(snapshot)
        built.clear()
        built.update({"key": snapshot_key, "bytes": data})
        return data

    if _DOWNLOAD_TAKES_CALLABLE:
        st.download_button(
            _t("تنزيل ملف إكسل", "Download Excel file"),
            data=build,
            file_name=result.get("name") or "tables.xlsx",
            mime=_EXCEL_MIME,
            type="primary",
            width="stretch",
            key="excel_download",
        )
        st.caption(_t("الملف يُبنى عند الضغط على التنزيل، بكل التصحيحات حتى الآن.", "The file is built when you download it, with every correction so far."))
        return
    # Older Streamlit: the file is prepared on request, then downloaded.
    if built.get("key") == snapshot_key and built.get("bytes"):
        st.download_button(
            _t("تنزيل ملف إكسل", "Download Excel file"),
            data=built["bytes"],
            file_name=result.get("name") or "tables.xlsx",
            mime=_EXCEL_MIME,
            type="primary",
            width="stretch",
            key="excel_download",
        )
        return
    if st.button(_t("تجهيز ملف الإكسل للتنزيل", "Prepare the Excel file for download"), type="primary", width="stretch", key="excel_prepare"):
        with st.spinner(_t("جارٍ بناء ملف الإكسل…", "Building the Excel file…")):
            build()
        _rerun_review()


# Built workbooks per review session (one entry per open result).
_EXCEL_BUILT: dict[int, dict] = {}


def _download_takes_callable() -> bool:
    try:
        return "callable" in (st.download_button.__doc__ or "").split("file_name")[0]
    except Exception:
        return False


_DOWNLOAD_TAKES_CALLABLE = _download_takes_callable()


def _timing_rows(events: list[dict]) -> list[tuple[str, float]]:
    """One line per page, and one line for every weak-cell retry."""
    named = {
        "open_pdf": _t("فتح الملف", "Open the file"),
        "cache": _t("من الذاكرة", "From memory"),
        "pages_elapsed": _t("قراءة الصفحات معاً", "Reading the pages"),
        "figures": _t("الصور", "Pictures"),
        "validation": _t("التحقق", "Checks"),
        "validation_after_review": _t("التحقق بعد المراجعة", "Checks after review"),
        "build_excel": _t("بناء ملف إكسل", "Build the Excel file"),
    }
    head: list[tuple[str, float]] = []
    tail: list[tuple[str, float]] = []
    pages: dict[str, dict[str, float]] = {}
    retry = second = ladder = 0.0
    retry_n = second_n = ladder_n = 0
    for item in events:
        name = str(item.get("name") or "")
        seconds = round(float(item.get("seconds") or 0), 2)
        if "_retry_" in name:
            retry += seconds
            retry_n += 1
        elif "_second_" in name:
            second += seconds
            second_n += 1
        elif "_ladder_" in name:
            ladder += seconds
            ladder_n += 1
        elif name.startswith("page_") and name.endswith("_ocr"):
            pages.setdefault(name.split("_")[1], {})["ocr"] = seconds
        elif name.endswith("_arabic_columns"):
            pages.setdefault(name.split("_")[1], {})["arabic"] = seconds
        elif name.endswith("_plate_band"):
            pages.setdefault(name.split("_")[1], {})["plate"] = seconds
        elif name.endswith("_color_band"):
            pages.setdefault(name.split("_")[1], {})["color"] = seconds
        elif name in {"validation", "validation_after_review", "build_excel"}:
            tail.append((named[name], seconds))
        elif name in named:
            head.append((named[name], seconds))
    body: list[tuple[str, float]] = []
    for page in sorted(pages, key=lambda item: int(item) if str(item).isdigit() else 0):
        info = pages[page]
        body.append((_t(f"صفحة {page}: قراءة", f"Page {page}: reading"), info.get("ocr", 0)))
        if info.get("plate") or info.get("color"):
            body.append((_t(f"صفحة {page}: عمود اللوحة واللون", f"Page {page}: plate and colour columns"), round(info.get("plate", 0) + info.get("color", 0), 2)))
        if "arabic" in info:
            body.append((_t(f"صفحة {page}: الصنع واللون", f"Page {page}: make and colour"), info.get("arabic", 0)))
    if retry_n:
        body.append((_t(f"إعادة خلايا ضعيفة ({retry_n})", f"Weak cells read again ({retry_n})"), round(retry, 2)))
    if second_n:
        body.append((_t(f"المحرك الثاني على خلايا ضعيفة ({second_n})", f"Second engine on weak cells ({second_n})"), round(second, 2)))
    if ladder_n:
        body.append((_t(f"تباين وتصحيح الميل ({ladder_n})", f"Contrast and deskew ({ladder_n})"), round(ladder, 2)))
    return head + body + tail


def _advanced_excel(result: dict, items: list[dict]) -> None:
    """Tools that are not part of the normal review."""
    with st.expander(_t("متقدم", "Advanced"), expanded=False):
        developer = st.checkbox(
            _t("ملف المطوّر: أوراق المصدر والصفوف المستبعدة", "Developer file: source sheets and excluded rows"),
            value=bool(result.get("developer")),
            key="excel_developer",
        )
        if bool(developer) != bool(result.get("developer")):
            result["developer"] = bool(developer)
            st.session_state[_EXCEL_RESULT] = result
            _rerun_review()
        timings = list(result.get("timings") or [])
        if timings:
            st.caption(_t("أوقات آخر استخراج بالثواني. قراءة الصفحات معاً هي الانتظار، ومجموع الصفحات قد يكون أكبر لأن العمل يتداخل.", "Times of the last extraction in seconds. Reading the pages is the wait; the page total can be larger because the work overlaps."))
            st.dataframe(pd.DataFrame(_timing_rows(timings), columns=[_t("المرحلة", "Step"), _t("ثوانٍ", "Seconds")]), hide_index=True, width="stretch", height=280)
        columns = list(result.get("columns") or [])
        rows = list(result.get("rows") or [])
        pages = list(result.get("page_numbers") or [])
        st.caption(_t("ملء من الأعلى: ينسخ الصنع أو اللون الفارغ من أقرب صف أعلاه في الصفحة نفسها.", "Fill from above: copies an empty make or colour from the nearest row above on the same page."))
        if st.button(_t("ملء من الأعلى", "Fill from above"), key="excel_fill_above_view"):
            started = time.perf_counter()
            before = [list(row) for row in rows]
            updated, _changed = fill_blank_fields_from_above(columns, rows, pages, ["make", "color"], None)
            result["rows"] = updated
            edits = _sheet_edits(columns, updated, before)
            _clear_changed_notes(columns, updated, edits)
            result["revision"] = int(result.get("revision") or 0) + 1
            result.pop("review_cache", None)
            _mark_action(result, started, edits)
            st.session_state[_EXCEL_RESULT] = result
            _rerun_review()
        st.caption(_t("تصحيح التواريخ: يوحّد التاريخ المكتمل إلى YYYY-MM-DD ولا يخترع سنة ولا يبدّل تاريخاً خاطئاً.", "Fix dates: writes complete dates as YYYY-MM-DD; it never invents a year or changes a wrong date."))
        if st.button(_t("تصحيح التواريخ", "Fix dates"), key="excel_normalize_dates"):
            started = time.perf_counter()
            before = [list(row) for row in rows]
            updated, _changed = normalize_edited_dates(columns, rows, None)
            result["rows"] = updated
            edits = _sheet_edits(columns, updated, before)
            _clear_changed_notes(columns, updated, edits)
            result["revision"] = int(result.get("revision") or 0) + 1
            result.pop("review_cache", None)
            _mark_action(result, started, edits)
            st.session_state[_EXCEL_RESULT] = result
            _rerun_review()
        st.caption(_t("إعادة قراءة صفحة: تعيد استخراج صفحة واحدة فقط، وتترك باقي الصفحات.", "Re-read a page: reads one page again and leaves the others."))
        page_count = int(result.get("page_count") or 0) or max(pages or [1])
        mode = st.selectbox(
            _t("طريقة القراءة", "Reading method"),
            [code for code, _label in _EXCEL_MODES],
            format_func=lambda code: _t(dict(_EXCEL_MODES)[code], _EXCEL_MODES_EN[code]),
            key=_wkey("excel_mode_advanced"),
        )
        st.caption(_t("تلقائي يختار الطريقة. شبكة الخطوط للجداول المرسومة. إحداثيات الكلمات عندما تبهت الخطوط. مسح ضوئي للصفحة المصورة.", "Auto picks the method. Ruled grid for drawn tables. Word positions when the lines are faint. Scan for a scanned page."))
        rescan_page = st.selectbox(_t("الصفحة", "Page"), list(range(1, int(page_count) + 1)), key="excel_rescan_page")
        if st.button(_t("إعادة قراءة الصفحة", "Re-read the page"), key="excel_rescan", disabled=not result.get("pdf")):
            with st.status(_t(f"إعادة قراءة الصفحة {rescan_page}...", f"Reading page {rescan_page} again..."), expanded=True) as status_box:
                try:
                    _rescan_excel_page(result, int(rescan_page), str(mode))
                except (ExcelError, ValueError) as exc:
                    _fail(status_box, exc)
                    return
                except Exception as exc:
                    _fail(status_box, exc, unexpected=True)
                    return
                result.pop("review_cache", None)
                result["dirty"] = True
                status_box.update(label=_t(f"اكتملت قراءة الصفحة {rescan_page}. الملف يُبنى عند التنزيل.", f"Page {rescan_page} read again. The file is built when you download it."), state="complete", expanded=False)
            st.session_state[_EXCEL_RESULT] = result
            _rerun_review()
        _data, _data_pages, excluded, excluded_pages = partition_rows(columns, rows, pages)
        st.caption(_t("صفوف مستبعدة: ترويسات وفراغات لا تُحسب ضمن المركبات.", "Excluded rows: headers and gaps not counted as vehicles."))
        if excluded:
            excluded_frame = pd.DataFrame(
                [[blank_text(cell) for cell in list(row) + [""] * max(0, len(columns) - len(row))][: len(columns)] for row in excluded],
                columns=columns,
            )
            excluded_frame.insert(0, "الصفحة", excluded_pages)
            st.dataframe(excluded_frame.fillna("").astype(str), width="stretch", hide_index=True, height=220, column_config=_headings(excluded_frame))
        else:
            st.caption(_t("لا توجد صفوف مستبعدة.", "No excluded rows."))
        _offer_vision(result, items)
        st.caption(
            _t(
                f"مكتبة الأشكال: {crop_library_count()} شكلاً أكده المراجع. تبقى على هذا الجهاز، وتُستخدم عندما يقل تكرار القراءة عن 8.",
                f"Shape library: {crop_library_count()} shapes confirmed by the reviewer. Kept on this computer and used when a reading repeats fewer than 8 times.",
            )
        )
        st.download_button(
            _t("تصدير مكتبة الأشكال", "Export the shape library"),
            export_crop_library(),
            file_name="learned_crops.zip",
            mime="application/zip",
            key="excel_crop_library_download",
        )
        if st.button(_t("حذف مكتبة الأشكال", "Delete the shape library"), key="excel_crop_library_delete"):
            clear_crop_library()
            st.caption(_t("حُذفت مكتبة الأشكال.", "The shape library was deleted."))
        st.caption(_t("القاموس: يحفظ تصحيحاً لإعادة استخدامه في ملف لاحق.", "Dictionary: keeps a correction to reuse in a later file."))
        learned = load_corrections()
        learned_bytes = json.dumps(learned, ensure_ascii=False, indent=2).encode("utf-8")
        st.download_button(
            _t("تصدير القاموس", "Export the dictionary"),
            learned_bytes,
            file_name="learned_corrections.json",
            mime="application/json",
            key="excel_dictionary_download",
        )
        uploaded = st.file_uploader(_t("استيراد القاموس", "Import the dictionary"), type=["json"], key="learned_import")
        if uploaded is not None:
            token = uploaded.getvalue()
            if st.session_state.get("learned_token") != token:
                try:
                    incoming = json.loads(token.decode("utf-8"))
                    if isinstance(incoming, dict):
                        merged = load_corrections()
                        for field, pairs in incoming.items():
                            if isinstance(pairs, dict):
                                merged.setdefault(str(field), {}).update({str(key): str(value) for key, value in pairs.items()})
                        save_corrections(merged)
                        st.session_state["learned_token"] = token
                        st.caption(_t("تم دمج القاموس.", "The dictionary was merged."))
                except (UnicodeDecodeError, json.JSONDecodeError):
                    st.caption(_t("ملف القاموس غير صالح.", "The dictionary file is not valid."))
    del items


def _show_excel_result() -> None:
    result = st.session_state.get(_EXCEL_RESULT)
    if not result:
        return
    result["strict"] = bool(st.session_state.get("excel_strict", result.get("strict", True)))
    if "rows" not in result:
        st.success(_t("الورقة تُفتح من اليمين داخل إكسل.", "The sheet is ready to download."), title=_t("تم إنشاء ملف إكسل", "Excel file created"))
        if result.get("bytes"):
            st.download_button(
                _t("تنزيل ملف إكسل", "Download Excel file"),
                data=result["bytes"],
                file_name=result["name"],
                mime=_EXCEL_MIME,
                type="primary",
                width="stretch",
                key="excel_download_legacy",
            )
        return
    _excel_review_area()



_FORMATS = {
    "word": ("Word", "W", "#2B579A", ("مستند قابل للتعديل", "Editable document")),
    "excel": ("Excel", "X", "#217346", ("جداول وأرقام", "Tables and figures")),
    "pptx": ("PowerPoint", "P", "#C43E1C", ("عرض تقديمي", "Presentation")),
}


def _logo_uri() -> str:
    """The company logo as a data address, so it shows without a file server."""
    path = _Path(__file__).resolve().parent / "packaging" / "logo.png"
    try:
        return "data:image/png;base64," + base64.b64encode(path.read_bytes()).decode("ascii")
    except OSError:
        return ""


def _header() -> None:
    logo = _logo_uri()
    picture = f'<div class="brand-mark"><img src="{logo}" alt=""></div>' if logo else ""
    st.markdown(
        f"""
        <section class="brand">
          {picture}
          <div class="brand-name">{_t("محوّل المستندات", "Document Converter")}</div>
          <div class="brand-owner">{_t("مجموعة عبد اللطيف العيسى", "Abdullatif Alissa Group")}</div>
          <h1>{_t("تحويل المستندات <em>بدقة واحترافية</em>", "Document conversion, <em>accurate and professional</em>")}</h1>
          <p class="brand-lead">{_t("تحويل ملفات PDF العربية والإنجليزية إلى Word وExcel وPowerPoint مع الحفاظ على التنسيق الأصلي", "Convert Arabic and English PDF files to Word, Excel and PowerPoint while keeping the original layout")}</p>
          <div class="brand-rule"></div>
        </section>
        """,
        unsafe_allow_html=True,
    )


def _format_tiles_css(choices: list[str]) -> str:
    """Each format card gets its own letter, colour and one-line note."""
    rules = []
    for index, key in enumerate(choices, start=1):
        _, letter, colour, notes = _FORMATS[key]
        note = _t(*notes)
        item = f'.st-key-format [role="radiogroup"] > div:nth-child({index}) > [data-testid="stRadioOption"]'
        rules.append(f'{item}::before {{ content: "{letter}"; background: {colour}; }}')
        rules.append(f'{item}::after {{ content: "{note}"; }}')
    return "<style>" + "\n".join(rules) + "</style>"


def _language_css() -> str:
    """Words drawn by the stylesheet (drop zone), and the page direction."""
    drop = _t("أفلت ملف PDF هنا", "Drop a PDF here")
    pick = _t("اختيار ملف", "Choose file")
    css = (
        f'[data-testid="stFileUploaderDropzoneInstructions"] span::after {{ content: "{drop}"; }}'
        f'[data-testid="stFileUploaderDropzone"] > span > button p::after {{ content: "{pick}"; }}'
    )
    if _en():
        css += (
            'html, body, .stApp, [data-testid="stAppViewContainer"] { direction: ltr; }'
            ".st-key-lang { left: auto; right: 24px; }"
        )
    return "<style>" + css + "</style>"


# Settings whose wording changes with the language: each language has its own
# widget, and the choice is carried over when the language is switched.
_TRANSLATED_WIDGETS = (
    "ui_layout", "ui_direction", "ui_password", "ui_pages", "word_tables", "word_merge",
    "word_preserve", "word_lock_header", "word_lock_footer", "word_verify", "word_font", "excel_strict", "excel_mode", "excel_mode_advanced",
)


def _wkey(name: str) -> str:
    return f"{name}__{'en' if _en() else 'ar'}"


def _switch_language() -> None:
    old = _wkey("")
    st.session_state["ui_lang"] = "ar" if _en() else "en"
    new = _wkey("")
    for name in _TRANSLATED_WIDGETS:
        if name + old in st.session_state:
            st.session_state[name + new] = st.session_state[name + old]


def _language_switch() -> None:
    with st.container(key="lang"):
        st.button("English" if not _en() else "العربية", key="ui_lang_switch", on_click=_switch_language)


def _render_home() -> None:
    choices = ["word", "pptx"] if _excel_hidden() else ["word", "excel", "pptx"]
    with st.container(key="home"):
        uploaded = st.file_uploader(
            _t("ملف PDF", "PDF file"),
            type=["pdf"],
            key="main_pdf",
            label_visibility="collapsed",
        )
        for slot in choices:
            _remember_upload(slot, uploaded)
        st.markdown(_format_tiles_css(choices), unsafe_allow_html=True)
        with st.container(key="format"):
            target = st.radio(
                _t("حوّل إلى", "Convert to"),
                options=choices,
                format_func=lambda item: _FORMATS[item][0],
                horizontal=True,
                key="ui_format",
                label_visibility="collapsed",
            )
        with st.container(key="controls"):
            if target == "excel":
                left, middle, button = st.columns([2.4, 1.5, 1.3], vertical_alignment="center")
                with left:
                    st.markdown(f'<p class="excel-hint">{_t("الجداول والفواتير إلى أوراق عمل", "Tables and invoices to worksheets")}</p>', unsafe_allow_html=True)
                layout = "editable"
            else:
                left, middle, button = st.columns([2.4, 1.5, 1.3], vertical_alignment="center")
                with left:
                    with st.container(key="mode"):
                        layout = st.radio(
                            _t("الشكل", "Layout"),
                            options=("editable", "faithful"),
                            format_func=lambda item: _t("قابل للتعديل", "Editable") if item == "editable" else _t("مطابق للأصل", "Same as PDF"),
                            horizontal=True,
                            key=_wkey("ui_layout"),
                            label_visibility="collapsed",
                        )
            with middle:
                if target == "pptx":
                    direction = "auto"
                else:
                    direction = st.selectbox(
                        _t("الاتجاه", "Direction"),
                        options=("auto", "rtl", "ltr"),
                        format_func=lambda item: {
                            "auto": _t("الاتجاه: تلقائي", "Direction: auto"),
                            "rtl": _t("الاتجاه: عربي", "Direction: Arabic"),
                            "ltr": _t("الاتجاه: إنجليزي", "Direction: English"),
                        }[item],
                        key=_wkey("ui_direction"),
                        label_visibility="collapsed",
                    )
            with button:
                go = st.button(
                    _t("تحويل ←", "Convert →"),
                    key="ui_convert",
                    type="primary",
                    width="stretch",
                    disabled=uploaded is None,
                )
        with st.expander(_t("خيارات إضافية", "More options"), expanded=False):
            password = st.text_input(
                _t("كلمة المرور، إن كان الملف محمياً", "Password, if the file is protected"),
                type="password",
                key=_wkey("ui_password"),
                help=_t("اترك الحقل فارغاً إذا كان الملف يُفتح من غير كلمة مرور.", "Leave empty if the file opens without a password."),
            )
            if target != "excel":
                page_spec = st.text_input(
                    _t("نطاق الصفحات", "Pages"),
                    value="",
                    key=_wkey("ui_pages"),
                    placeholder=_t("كل الصفحات، أو 1-5، أو 3,4,7", "All pages, or 1-5, or 3,4,7"),
                    help=_t("اتركه فارغاً لتحويل كل الصفحات.", "Leave empty to convert every page."),
                )
            if target == "word":
                tables_mode = st.radio(
                    _t("الجداول والرسوم", "Tables and drawings"),
                    options=("editable", "visual"),
                    format_func=lambda item: _t("جدول قابل للتعديل", "Editable table") if item == "editable" else _t("كتلة بصرية ثابتة", "Fixed picture"),
                    horizontal=True,
                    key=_wkey("word_tables"),
                )
                merge = st.checkbox(_t("دمج الأسطر في فقرات متصلة", "Join lines into paragraphs"), value=True, key=_wkey("word_merge"))
                preserve = st.checkbox(_t("الحفاظ على الصفحة الأولى / الغلاف كصورة", "Keep the first page / cover as a picture"), value=False, key=_wkey("word_preserve"))
                lock_header = st.checkbox(_t("تثبيت الهيدر", "Fixed header"), value=True, key=_wkey("word_lock_header"))
                lock_footer = st.checkbox(_t("تثبيت الفوتر", "Fixed footer"), value=True, key=_wkey("word_lock_footer"))
                verify_text = st.checkbox(
                    _t("التحقق من النص بقراءة صورة الصفحة (أبطأ، أدق)", "Check the text against the page picture (slower, safer)"),
                    value=True,
                    key=_wkey("word_verify"),
                    help=_t(
                        "يقرأ كل صفحة من صورتها بالتعرف الضوئي ويقارن كلماتها وأرقامها بملف الوورد، ثم يعرض أي اختلاف لتراجعه. لا يغيّر الملف.",
                        "Reads each page from its picture with OCR and compares its words and numbers with the Word file, then lists any difference to review. It does not change the file.",
                    ),
                )
                font_choice = st.selectbox(
                    _t("الخط", "Font"),
                    options=("auto", "Times New Roman", "Arial", "Calibri", "Simplified Arabic"),
                    format_func=lambda item: _t("خط الـ PDF الأصلي (تلقائي)", "The PDF's own font (auto)") if item == "auto" else item,
                    key=_wkey("word_font"),
                    help=_t(
                        "تلقائي: خط الـ PDF نفسه إذا كان موجوداً على هذا الجهاز، وإلا Times New Roman. أو خط واحد لكل الملف.",
                        "Auto: the PDF's own font when this computer has it, otherwise Times New Roman. Or one font for the whole file.",
                    ),
                )
            if target == "excel":
                strict = st.checkbox(
                    _t("بدون تخمين", "No guessing"),
                    value=True,
                    key=_wkey("excel_strict"),
                    help=_t("الخانة الفارغة تبقى فارغة ولا تُنسخ من الصف الأعلى.", "An empty cell stays empty instead of copying the row above."),
                )
                read_mode = st.radio(
                    _t("وضع القراءة", "Reading mode"),
                    ["accurate", "fast"],
                    format_func=lambda item: _t("دقيق", "Accurate") if item == "accurate" else _t("سريع", "Fast"),
                    horizontal=True,
                    key=_wkey("excel_mode"),
                )
                os.environ["PDF_TOOL_MODE"] = read_mode
        for name in _TRANSLATED_WIDGETS:
            if _wkey(name) in st.session_state:
                st.session_state[name] = st.session_state[_wkey(name)]
        if target == "excel" and uploaded is not None:
            try:
                from engine.benchmark import estimate_text

                guess = estimate_text(uploaded.getvalue())
            except Exception:
                guess = ""
            if guess and not _en():
                st.caption(guess)
    if go and uploaded is not None:
        if target == "word":
            _run_word(
                uploaded,
                password,
                WordOptions(
                    preserve_first_page=bool(preserve),
                    lock_header=bool(lock_header),
                    lock_footer=bool(lock_footer),
                    page_spec=page_spec or "",
                    merge_paragraphs=bool(merge),
                    tables_as_images=tables_mode == "visual",
                    fit_a4=True,
                    direction=str(direction or "auto"),
                    mode=str(layout or "editable"),
                    font=str(font_choice or ""),
                ),
                verify=bool(verify_text),
            )
        elif target == "pptx":
            _run_pptx(uploaded, password, "picture" if layout == "faithful" else "editable", page_spec or "")
        else:
            _run_excel(uploaded, password, bool(strict), str(direction or "auto"))
    if target == "word":
        _show_word_result()
    elif target == "pptx":
        _show_pptx_result()
    else:
        _show_excel_result()


def _desktop() -> bool:
    """Running inside the Windows app window (desktop_app.pyw)."""
    return os.environ.get("PDF_TOOL_DESKTOP") == "1"


def _excel_hidden() -> bool:
    """The Excel tab is still being finished; the Windows app leaves it out."""
    return os.environ.get("PDF_TOOL_HIDE_EXCEL") == "1"


def _page_icon():
    path = _Path(__file__).resolve().parent / "packaging" / "icon.png"
    return str(path) if path.is_file() else "📄"


def main() -> None:
    st.set_page_config(
        page_title="PDF Converter" if _desktop() else "محوّل المستندات",
        page_icon=_page_icon(),
        layout="wide",
        initial_sidebar_state="collapsed",
        menu_items={
            "Get Help": None,
            "Report a bug": None,
            "About": "تحويل محلي من PDF إلى وورد وإكسل. الملفات تُعالج على هذا الجهاز.",
        },
    )
    st.markdown(_CSS, unsafe_allow_html=True)
    if _desktop():
        st.markdown(_DESKTOP_CSS, unsafe_allow_html=True)
    st.markdown(_language_css(), unsafe_allow_html=True)
    _language_switch()
    _header()
    if _IMPORT_ERROR is not None:
        st.error(_t("تعذّر تحميل أدوات التحويل. ثبّت المتطلبات ثم أعد تشغيل التطبيق: pip install -r requirements.txt", "Could not load the conversion tools. Install the requirements, then restart the app: pip install -r requirements.txt"))
        st.exception(_IMPORT_ERROR)
        return
    _render_home()
    try:
        from engine.ocr_status import describe
        from engine.version import VERSION

        level, text = describe()
        if _en():
            text = {
                "error": "No engine to read scanned pages is installed on this computer.",
                "warn": "Reading scanned pages works, with fewer engines on this computer.",
            }.get(level, text)
        with st.container(key="status"):
            if level == "error":
                st.error(text)
            elif level == "warn":
                st.warning(text)
        status = _t("الإصدار ", "Version ") + VERSION
    except Exception as exc:
        status = _t("تعذّر فحص محركات القراءة. ", "Could not check the reading engines. ") + str(exc)
    st.markdown(
        f'<p class="foot">{_t("تتم المعالجة على هذا الجهاز فقط", "Files are processed on this computer only")} · {html.escape(status)}</p>',
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
