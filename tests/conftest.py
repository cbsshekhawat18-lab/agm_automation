"""Shared fixtures + helpers for the AGM Final Set test suite.

Every test works on a throw-away copy of sample/Master_Input_DEMO.xlsx so the
real workbooks under master/ are never touched. The loader writes derived AGM
values back into the workbook it reads, which is another reason the tests must
never point at a file we care about.
"""

import os
import shutil
import sys

import pytest
from docx import Document
from openpyxl import load_workbook

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEMO_WORKBOOK = os.path.join(PROJECT_ROOT, "sample", "Master_Input_DEMO.xlsx")

# The app puts scripts/ on sys.path at runtime; mirror that here.
sys.path.insert(0, os.path.join(PROJECT_ROOT, "scripts"))


# ---------------------------------------------------------------------------
# Workbook fixture builder
# ---------------------------------------------------------------------------
class MasterWorkbook:
    """A temp copy of the demo workbook with helpers to mutate input cells."""

    #: Column layout of the RelatedParty tab (header on row 4, data from row 5).
    RPT_COLUMNS = {
        "sno": 1, "pan_cin": 2, "name": 3, "related_director": 4,
        "relationship": 5, "nature_of_contract": 6, "duration": 7,
        "salient_terms": 8, "max_value": 9, "board_approval_date": 10,
        "advances": 11, "special_resolution_date": 12, "mgt14_srn": 13,
    }

    def __init__(self, path):
        self.path = path

    # -- Company / Auditor style key-value tabs -----------------------------
    def set_kv(self, sheet, label, value):
        """Set the value (column C) of the row whose label (column B) matches
        `label`, ignoring any trailing '*'. Raises if the label isn't there —
        a silent no-op would make a test pass for the wrong reason."""
        wb = load_workbook(self.path)
        ws = wb[sheet]
        target = label.strip().rstrip("*").strip().lower()
        for r in range(1, ws.max_row + 1):
            cell = ws.cell(row=r, column=2).value
            if cell and str(cell).strip().rstrip("*").strip().lower() == target:
                ws.cell(row=r, column=3).value = value
                wb.save(self.path)
                return r
        raise AssertionError(f"No '{label}' row on the {sheet} tab")

    def get_kv_row(self, sheet, label):
        wb = load_workbook(self.path, data_only=True)
        ws = wb[sheet]
        target = label.strip().rstrip("*").strip().lower()
        for r in range(1, ws.max_row + 1):
            cell = ws.cell(row=r, column=2).value
            if cell and str(cell).strip().rstrip("*").strip().lower() == target:
                return r
        raise AssertionError(f"No '{label}' row on the {sheet} tab")

    def set_toggle(self, key, value):
        wb = load_workbook(self.path)
        ws = wb["Toggles"]
        for r in range(1, ws.max_row + 1):
            k = ws.cell(row=r, column=2).value
            if k and str(k).strip() == key:
                ws.cell(row=r, column=3).value = value
                wb.save(self.path)
                return r
        raise AssertionError(f"No '{key}' toggle on the Toggles tab")

    # -- Financials ---------------------------------------------------------
    def set_financial(self, label, current=None, previous=None):
        """Write the current (col C) and/or previous (col D) figure for a row."""
        wb = load_workbook(self.path)
        ws = wb["Financials"]
        target = label.strip().lower()
        for r in range(1, ws.max_row + 1):
            cell = ws.cell(row=r, column=2).value
            if cell and str(cell).strip().lower() == target:
                if current is not None:
                    ws.cell(row=r, column=3).value = current
                if previous is not None:
                    ws.cell(row=r, column=4).value = previous
                wb.save(self.path)
                return r
        raise AssertionError(f"No '{label}' row on the Financials tab")

    def clear_previous_year_financials(self):
        """Blank the whole 'Year Ended (Previous)' column — the first-FY case."""
        wb = load_workbook(self.path)
        ws = wb["Financials"]
        for r in range(5, ws.max_row + 1):
            if ws.cell(row=r, column=2).value:
                ws.cell(row=r, column=4).value = None
        wb.save(self.path)

    # -- RelatedParty -------------------------------------------------------
    def add_rpt_row(self, **fields):
        """Append one RelatedParty row. Field names match RPT_COLUMNS keys."""
        unknown = set(fields) - set(self.RPT_COLUMNS)
        assert not unknown, f"Unknown RelatedParty field(s): {sorted(unknown)}"
        wb = load_workbook(self.path)
        ws = wb["RelatedParty"]
        r = 5
        while ws.cell(row=r, column=3).value:
            r += 1
        fields.setdefault("sno", r - 4)
        for key, value in fields.items():
            ws.cell(row=r, column=self.RPT_COLUMNS[key]).value = value
        wb.save(self.path)
        return r

    def clear_rpt_rows(self):
        wb = load_workbook(self.path)
        ws = wb["RelatedParty"]
        for r in range(5, ws.max_row + 1):
            for c in self.RPT_COLUMNS.values():
                ws.cell(row=r, column=c).value = None
        wb.save(self.path)


@pytest.fixture
def master(tmp_path):
    """A fresh, writable copy of the shipped demo workbook."""
    dst = tmp_path / "Master_Input.xlsx"
    shutil.copy(DEMO_WORKBOOK, dst)
    return MasterWorkbook(str(dst))


# ---------------------------------------------------------------------------
# Generation + document inspection helpers
# ---------------------------------------------------------------------------
@pytest.fixture
def generate(tmp_path):
    """generate(master) -> path to the produced Final_Set.docx."""
    from loader import load_master
    from gen_final_set import build_final_set

    counter = {"n": 0}

    def _generate(mw):
        counter["n"] += 1
        out = tmp_path / f"Final_Set_{counter['n']}.docx"
        build_final_set(load_master(mw.path), str(out))
        return str(out)

    return _generate


def paragraph_texts(docx_path):
    """Every top-level paragraph's text (tables excluded)."""
    return [p.text for p in Document(docx_path).paragraphs]


def all_text(docx_path):
    """Body paragraphs + every table cell, flattened into one string."""
    doc = Document(docx_path)
    chunks = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            chunks.extend(cell.text for cell in row.cells)
    return "\n".join(chunks)


def find_table(docx_path, first_header):
    """Return the first table whose top-left cell equals `first_header`.

    Several tables share a leading "S. No." cell — use find_table_by_headers
    when you need a specific one.
    """
    for tbl in Document(docx_path).tables:
        if tbl.rows and tbl.rows[0].cells[0].text.strip() == first_header:
            return tbl
    return None


def find_table_by_headers(docx_path, headers):
    """Return the first table whose header row matches `headers` exactly."""
    want = [h.strip() for h in headers]
    for tbl in Document(docx_path).tables:
        if tbl.rows and [c.text.strip() for c in tbl.rows[0].cells] == want:
            return tbl
    return None


def body_alignments(tbl):
    """Paragraph alignments of every body (non-header) cell in a table."""
    return [p.alignment
            for row in tbl.rows[1:]
            for cell in row.cells
            for p in cell.paragraphs]
