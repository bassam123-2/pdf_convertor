"""The contents page of the competition guide extract (iLovePDF split)."""

from pathlib import Path

import fitz
import pytest

from core import docx_converter as dc
from core import font_repair

GUIDE = Path(__file__).parent / "corpus" / "files" / "guide_split_7p.pdf"


def _installed(name: str) -> bool:
    try:
        return bool(font_repair._family_files().get(font_repair._key_name(name)))
    except Exception:
        return False


@pytest.mark.skipif(not GUIDE.exists(), reason="corpus file missing")
@pytest.mark.skipif(not _installed("SakkalMajalla-Bold") and not _installed("Sakkal Majalla"),
                    reason="Sakkal Majalla is not installed (it ships with Windows)")
def test_page_numbers_keep_their_own_font_subset():
    # The page embeds Sakkal Majalla Bold five times, each subset numbering
    # its glyphs its own way. A two-digit page number read with the subset of
    # the title beside it became "3ء" for 28 and "آ4" for 39.
    with fitz.open(GUIDE) as document:
        atoms = dc._glyph_atoms(document[1])
        lines = ["".join(a.text for a in sorted(band, key=lambda a: a.x0)) for band in dc._cluster_baselines(atoms)]
    numbers = [line.replace(".", "").split()[0] for line in lines if line.count(".") > 20]
    assert numbers == ["3", "5", "6", "7", "8", "24", "25", "27", "28", "29", "30", "32", "33", "34", "36", "36", "38", "39"]
