# -*- coding: utf-8 -*-
"""PDF engines. Import a converter directly so the other one is not loaded."""

import os as _os

# Tesseract runs one thread per call. Pages are read in several processes at
# once, and with PaddleOCR beside it, OpenMP threads waiting for each other
# turned a half-second read of the plate column into a 60 s timeout.
_os.environ.setdefault("OMP_THREAD_LIMIT", "1")
