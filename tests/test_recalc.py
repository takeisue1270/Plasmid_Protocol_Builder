"""Recalculate built HiFi workbooks in LibreOffice and read the numbers the sheets show.

The other tests are offline and read formulas. These two check what the formulas
give: that a backbone prepared by PCR is counted and timed, and that blank rows
cannot be mistaken for a real sub. They are skipped when LibreOffice is not found.
"""

from __future__ import annotations

import os
import shutil
import subprocess

import make_protocol as mp
import openpyxl
import pytest
from conftest import hifi_row, write_csv

CANDIDATES = (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice")


def find_soffice():
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    return next((p for p in CANDIDATES if os.path.exists(p)), None)


SOFFICE = find_soffice()
pytestmark = pytest.mark.skipif(SOFFICE is None, reason="LibreOffice is not installed")


def build_and_recalc(tmp_path, rows, enzyme_template):
    design = write_csv(tmp_path / "design.csv", rows)
    out = tmp_path / "out"
    code = mp.main(["--design", str(design), "--template", str(enzyme_template),
                    "--out-dir", str(out), "--date", "261129"])
    assert code == 0
    built = next(out.glob("261129.*.xlsx"))
    calc = tmp_path / "calc"
    profile = (tmp_path / "profile").as_uri()
    done = subprocess.run(
        [SOFFICE, f"-env:UserInstallation={profile}", "--headless", "--convert-to", "xlsx",
         "--outdir", str(calc), str(built)],
        capture_output=True, timeout=300)
    if done.returncode != 0 or not (calc / built.name).exists():
        pytest.skip("LibreOffice could not convert the workbook")
    return openpyxl.load_workbook(calc / built.name, data_only=True)


def test_a_backbone_made_by_pcr_is_counted_and_sets_the_extension_time(tmp_path, enzyme_template):
    rows = [
        hifi_row(5, "p5", "EcoRI-HF", "BamHI-HF", "bb1", 5000, "O-1", "O-2", "t1", 1000),
        hifi_row(6, "p6", "BB-F", "BB-R", "bbPCR", 9000, "O-3", "O-4", "t2", 800),
        hifi_row(7, "p7", "BB-F", "BB-R", "bbPCR", 9000, "O-5", "O-6", "t3", 600),
    ]
    wb = build_and_recalc(tmp_path, rows, enzyme_template)
    pcr, hifi = wb["PCR"], wb["HiFi"]
    # three insert PCRs and one backbone PCR (subs 6 and 7 share a template and primer pair)
    assert pcr["C6"].value == 4
    assert pcr["E6"].value == "(insert tubes 3 + backbone tubes 1)"
    assert pcr["C7"].value == 6
    # the 9 kb backbone is the longest product: 5 s/kb -> 45 s (the inserts alone give 5 s)
    assert pcr["C8"].value == 9000 and pcr["C9"].value == 45
    assert pcr["B72"].value == 6 and pcr["B73"].value == 7
    assert pcr["A72"].value == "\u25a1" and pcr["A73"].value == '"'
    assert pcr["H72"].value == 45 and pcr["H73"].value in (None, "")
    assert "one tube is enough" in pcr["I73"].value
    # sub numbers 5, 6, 7 used to repeat the blank-row numbers 5, 6, 7 and made A8 equal 2
    assert hifi["A8"].value == 1
    sub_numbers = [hifi.cell(r, 12).value for r in range(9, 21)]
    assert sub_numbers[:3] == [5, 6, 7] and len(set(sub_numbers)) == 12


def test_a_longer_insert_still_sets_the_extension_time(tmp_path, enzyme_template):
    rows = [hifi_row(1, "p1", "BB-F", "BB-R", "bbShort", 3000, "O-1", "O-2", "t1", 6000)]
    wb = build_and_recalc(tmp_path, rows, enzyme_template)
    pcr = wb["PCR"]
    assert pcr["C6"].value == 2                          # one insert PCR and one backbone PCR
    assert pcr["C8"].value == 6000 and pcr["C9"].value == 30
    assert pcr["H71"].value == 15                        # timed on its own length
