"""End-to-end smoke tests: the shipped templates must load, validate and
generate without raising, and the combined edge cases must not interact badly.
"""

import os

import pytest
import validate_master
from conftest import PROJECT_ROOT, all_text, find_table, paragraph_texts
from loader import load_master

EMPTY_WORKBOOK = os.path.join(PROJECT_ROOT, "sample", "Master_Input_EMPTY.xlsx")


def test_demo_workbook_validates_clean(master):
    report = validate_master.validate_report(master.path)
    assert report["errors"] == []


def test_demo_workbook_generates_every_core_section(master, generate):
    out = generate(master)
    text = all_text(out)
    for heading in (
        "NOTICE",
        "DIRECTOR’S REPORT",
        "LIST OF SHAREHOLDERS AS ON",
        "ATTENDANCE",
    ):
        assert heading in text, f"missing section: {heading}"


def test_empty_template_still_reports_rather_than_crashes():
    """The blank template is the first thing a new user runs. It must produce a
    validation report, not a traceback."""
    report = validate_master.validate_report(EMPTY_WORKBOOK)
    assert report["errors"], "an entirely blank workbook should report errors"
    assert all({"tab", "row", "label", "message"} <= set(e) for e in report["errors"])


def test_first_year_company_with_related_party_transactions(master, generate):
    """Both fixes at once: no previous FY *and* a real RPT to disclose."""
    master.set_kv("Company", "Previous FY End Date", None)
    master.clear_previous_year_financials()
    master.set_toggle("RPT_Required", "YES")
    master.clear_rpt_rows()
    master.add_rpt_row(
        pan_cin="AAACS0000A",
        name="SAMPLE VENDOR PRIVATE LIMITED",
        related_director="DIRECTOR ONE",
        relationship="Common Directorship",
        nature_of_contract="Purchase of goods",
        duration="01/04/2025 to 31/03/2026",
        salient_terms="Rs. 12,00,000/- during the year",
        board_approval_date="15/04/2025",
    )

    assert validate_master.validate_report(master.path)["errors"] == []

    out = generate(master)
    text = all_text(out)
    assert "FORM NO. AOC-2" in paragraph_texts(out)
    assert "This being the first financial year of the Company" in text
    assert len(find_table(out, "Particulars").rows[0].cells) == 2


def test_first_year_company_without_related_party_transactions(master, generate):
    """The exact workbook the bug was reported against."""
    master.set_kv("Company", "Previous FY End Date", None)
    master.clear_previous_year_financials()
    master.set_toggle("RPT_Required", "NO")
    master.clear_rpt_rows()

    assert validate_master.validate_report(master.path)["errors"] == []

    out = generate(master)
    assert "FORM NO. AOC-2" not in paragraph_texts(out)
    assert len(find_table(out, "Particulars").rows[0].cells) == 2


def test_loader_leaves_previous_fy_end_blank_rather_than_inventing_one(master):
    master.set_kv("Company", "Previous FY End Date", None)
    data = load_master(master.path)
    assert data["agm"]["prev_fy_end"] == ""
    assert data["agm"]["curr_fy_end"] != ""


@pytest.mark.parametrize("toggle", ["YES", "NO"])
def test_rpt_toggle_never_breaks_generation(master, generate, toggle):
    master.set_toggle("RPT_Required", toggle)
    out = generate(master)
    assert os.path.getsize(out) > 0
