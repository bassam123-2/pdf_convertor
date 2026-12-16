# -*- mode: python ; coding: utf-8 -*-
"""
PDF Converter for Windows: one folder that runs on a PC with no Python and
no Tesseract installed.

    pyinstaller PDFTool.spec --noconfirm

Builds dist/PDF Converter/PDF Converter.exe. packaging/PDFTool.iss then
turns that folder into one installer. packaging/build.bat runs both, and
the "Windows app" workflow on GitHub does the same on every push.

Tesseract is copied from its usual install folder on the build PC, with the
English model from there and the Arabic model from tessdata/ in this repo.
"""

import os
from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_dynamic_libs, collect_submodules, copy_metadata

ROOT = Path(SPECPATH)
VENDOR = ROOT / "vendor" / "tesseract"
SYSTEM_TESS = Path(os.environ.get("TESSERACT_HOME", r"C:\Program Files\Tesseract-OCR"))


def _stage_tesseract() -> None:
    """Copy the build PC's Tesseract program and the models into vendor/."""
    import shutil

    if not (SYSTEM_TESS / "tesseract.exe").is_file():
        raise SystemExit(f"Install Tesseract once on this build PC ({SYSTEM_TESS}) so it can be copied into the app.")
    tessdata = VENDOR / "tessdata"
    tessdata.mkdir(parents=True, exist_ok=True)
    shutil.copy2(SYSTEM_TESS / "tesseract.exe", VENDOR / "tesseract.exe")
    for dll in SYSTEM_TESS.glob("*.dll"):
        shutil.copy2(dll, VENDOR / dll.name)
    # osd (page orientation) is not used: only English, and Arabic below.
    for name in ("eng.traineddata",):
        source = SYSTEM_TESS / "tessdata" / name
        if source.is_file():
            shutil.copy2(source, tessdata / name)
    # "tsv" output is a config file in tessdata/configs; without it the word
    # boxes come back empty.
    for folder in ("configs", "tessconfigs"):
        source = SYSTEM_TESS / "tessdata" / folder
        if source.is_dir():
            shutil.copytree(source, tessdata / folder, dirs_exist_ok=True)
    if not (tessdata / "configs" / "tsv").is_file():
        shutil.copytree(ROOT / "tessdata" / "configs", tessdata / "configs", dirs_exist_ok=True)
    if not (tessdata / "eng.traineddata").is_file():
        raise SystemExit("eng.traineddata was not found in the Tesseract install.")
    ara = ROOT / "tessdata" / "ara.traineddata"
    if not ara.is_file():
        raise SystemExit("tessdata/ara.traineddata is missing.")
    shutil.copy2(ara, tessdata / "ara.traineddata")


_stage_tesseract()

datas = [
    ("app.py", "."),
    ("excel_review.py", "."),
    ("page_images.py", "."),
    ("desktop_review.py", "."),
    ("arabic_pdf_to_docx.py", "."),
    ("pdf_to_excel.py", "."),
    ("core", "core"),
    ("utils", "utils"),
    ("engine", "engine"),
    (".streamlit", ".streamlit"),
    ("packaging/icon.png", "packaging"),
    ("packaging/logo.png", "packaging"),
    ("packaging/icon.ico", "packaging"),
    ("packaging/UPDATE.txt", "."),
    (str(VENDOR / "tessdata"), "tesseract/tessdata"),
    # PaddleOCR models (detector, Arabic and English recognisers): the first reader of scans.
    ("ocr_models", "ocr_models"),
]
# Tesseract is its own program: its files are copied as they are, not as
# Python libraries. As binaries, PyInstaller also copied every DLL they use
# into the app's root folder, a second time (about 90 MB more).
datas += [(str(path), "tesseract") for path in VENDOR.glob("*.dll")]
datas.append((str(VENDOR / "tesseract.exe"), "tesseract"))
binaries = []

# Modules the page imports only when a certain kind of PDF comes in (a
# scan, a broken font, a table in a picture): named here, or the frozen app
# would miss them on that page alone.
hiddenimports = ["excel_review", "page_images", "desktop_review", "multiprocessing", "tkinter", "tkinter.ttk", "tkinter.messagebox"]
for package in ("core", "engine", "utils"):
    hiddenimports += collect_submodules(package)
for package in ("fontTools", "img2table", "pdfplumber", "pdfminer", "docx", "pptx", "openpyxl", "thefuzz", "rapidfuzz", "winrt", "rapidocr", "omegaconf", "shapely", "pyclipper"):
    try:
        hiddenimports += [name for name in collect_submodules(package) if ".tests" not in name]
    except Exception:
        pass
hiddenimports += [
    name for name in collect_submodules("streamlit")
    if ".tests" not in name and ".testing" not in name
]

# Data files libraries read at run time: Word's blank template, the PDF
# character maps, Streamlit's page, the fonts' metric tables.
for package in ("streamlit", "altair", "docx", "pptx", "pdfminer", "fontTools", "img2table", "openpyxl", "pypdfium2_raw", "rapidocr", "omegaconf"):
    try:
        datas += collect_data_files(package)
    except Exception:
        pass
# python-docx finds its header and footer templates as "parts/../templates";
# the "parts" folder must exist on disk for that path to resolve.
datas += collect_data_files("docx", include_py_files=True)
binaries += collect_dynamic_libs("streamlit")
for package in ("cv2", "pypdfium2", "pypdfium2_raw", "onnxruntime", "shapely", "pyclipper"):
    try:
        binaries += collect_dynamic_libs(package)
    except Exception:
        pass

for distribution in (
    "streamlit", "altair", "pandas", "pyarrow", "pillow", "pymupdf", "pdfplumber", "pdfminer.six",
    "python-docx", "openpyxl", "fonttools", "img2table", "opencv-contrib-python", "pypdfium2",
    "numpy", "thefuzz", "rapidfuzz", "rapidocr", "onnxruntime", "omegaconf", "shapely",
):
    try:
        datas += copy_metadata(distribution)
    except Exception:
        pass

# Modules the app never imports (tests, notebooks, map charts, Arrow's
# network services, ONNX Runtime's model tools).
_EXCLUDES = [
    "pytest", "IPython", "jupyter", "notebook", "matplotlib", "scipy", "sklearn", "torch", "tensorflow",
    "numpy.tests", "pandas.tests", "pyarrow.tests", "pyarrow.flight", "pyarrow._flight", "pyarrow._s3fs",
    "pyarrow._gcsfs", "pyarrow._azurefs", "pyarrow._hdfs", "pyarrow.cuda", "pyarrow._cuda", "pydeck",
    "onnxruntime.transformers", "onnxruntime.quantization", "onnxruntime.tools", "onnxruntime.training",
    "onnx", "tkinter.test", "lib2to3", "pydoc_data", "fontTools.misc.testTools",
]
# Pictures are PNG and JPEG: Pillow's AVIF codec (optional, guarded) is
# left out with them.
# Files of the libraries above that are still copied as plain files:
# Arrow's Flight and cloud-storage libraries (pyarrow loads them only for
# those services), its C++ headers and sources, OpenCV's video codecs (no
# video is read), and RapidOCR's own models (the app ships its own in
# ocr_models/ and always passes them).
_DROP_FILES = (
    "arrow_flight", "arrow_python_flight", "arrow_s3", "pyarrow/include/", "pyarrow/src/", "pyarrow/tests/",
    "opencv_videoio_ffmpeg", "rapidocr/models/pp-ocr", "rapidocr/models/ch_ppocr",
    ".pxd", ".pyx", ".pxi", "pil/_avif",
)

a = Analysis(
    ["desktop_app.pyw"],
    pathex=[str(ROOT)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=["packaging/runtime_hook.py"],
    excludes=_EXCLUDES,
    noarchive=False,
)


def _wanted(entry) -> bool:
    """Library parts the app never loads; left out to keep the download small."""
    name = str(entry[0]).replace("\\", "/").lower()
    return not any(part in name for part in _DROP_FILES)


# Tesseract's DLLs live in tesseract/, beside tesseract.exe, which loads
# them from there. PyInstaller still copies each one into the root folder a
# second time (it treats any DLL as a library to analyse); those copies go.
# Windows and Python runtime files are never taken out, whoever else has them.
_SHARED = ("python", "vcruntime", "msvcp", "ucrtbase", "api-ms-", "concrt", "vcomp", "libffi", "sqlite3", "tcl", "tk")
_TESS_DLLS = {path.name.lower() for path in VENDOR.glob("*.dll") if not path.name.lower().startswith(_SHARED)}


def _root_copy_of_tesseract(entry) -> bool:
    name = str(entry[0]).replace("\\", "/")
    return "/" not in name and name.lower() in _TESS_DLLS


a.binaries = [entry for entry in a.binaries if _wanted(entry) and not _root_copy_of_tesseract(entry)]
a.datas = [entry for entry in a.datas if _wanted(entry)]
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PDF Converter",
    icon="packaging/icon.ico",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    version="packaging/file_version_info.txt",
    contents_directory="_internal",
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="PDF Converter",
)
