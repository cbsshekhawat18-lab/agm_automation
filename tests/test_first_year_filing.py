"""A company filing its first AGM has no previous financial year.

Reported bug: leaving 'Previous FY End Date' blank was a hard validation error,
so a first-year company could not generate at all.
"""

import validate_master
from conftest import all_text, find_table

PREV_FY_LABEL = "Previous FY End Date"
PREV_YEAR_SENTENCE = "along with previous year’s figures"
FIRST_YEAR_SENTENCE = "This being the first financial year of the Company"


def _first_year(mw):
    """Put the workbook into the first-year-of-filing state."""
    mw.set_kv("Company", PREV_FY_LABEL, None)
    mw.clear_previous_year_financials()
    return mw


def _messages(report, bucket, label):
    return [i["message"] for i in report[bucket] if i["label"] == label]


# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------
def test_blank_previous_fy_end_is_not_an_error(master):
    _first_year(master)
    report = validate_master.validate_report(master.path)

    assert not _messages(report, "errors", PREV_FY_LABEL)
    assert not any(i["label"] == PREV_FY_LABEL for i in report["errors"])


def test_blank_previous_fy_end_is_reported_as_info(master):
    _first_year(master)
    report = validate_master.validate_report(master.path)

    infos = _messages(report, "infos", PREV_FY_LABEL)
    assert len(infos) == 1
    assert "FIRST financial year" in infos[0]


def test_blank_previous_fy_end_with_previous_figures_is_an_error(master):
    """Losing typed figures silently would be worse than blocking the run."""
    master.set_kv("Company", PREV_FY_LABEL, None)
    master.set_financial("Total Revenue", previous=4500)

    report = validate_master.validate_report(master.path)
    errors = _messages(report, "errors", PREV_FY_LABEL)
    assert len(errors) == 1
    assert "previous-year figures" in errors[0]
    assert "Total Revenue" in errors[0]


def test_zero_previous_figures_do_not_count_as_data(master):
    """The template ships zeros in the tax rows; zeros are 'no figure'."""
    master.set_kv("Company", PREV_FY_LABEL, None)
    master.clear_previous_year_financials()
    master.set_financial("Current Tax", previous=0)
    master.set_financial("Deferred Tax", previous=0)

    report = validate_master.validate_report(master.path)
    assert not _messages(report, "errors", PREV_FY_LABEL)


def test_filled_previous_fy_end_produces_neither_info_nor_error(master):
    """The demo workbook is a normal multi-year company — stays silent."""
    report = validate_master.validate_report(master.path)

    assert not _messages(report, "errors", PREV_FY_LABEL)
    assert not _messages(report, "infos", PREV_FY_LABEL)


def test_validate_does_not_exit_for_a_first_year_workbook(master):
    """validate() hard-stops the app with SystemExit when a field is missing."""
    _first_year(master)
    validate_master.validate(master.path)  # must not raise


# ---------------------------------------------------------------------------
# Generated document
# ---------------------------------------------------------------------------
def test_financial_table_drops_the_previous_year_column(master, generate):
    _first_year(master)
    out = generate(master)

    tbl = find_table(out, "Particulars")
    assert tbl is not None
    headers = [c.text.strip() for c in tbl.rows[0].cells]
    assert len(headers) == 2
    assert headers[1].startswith("YEAR ENDED")
    assert all(len(row.cells) == 2 for row in tbl.rows)


def test_financial_table_keeps_both_columns_for_a_second_year_company(master, generate):
    out = generate(master)

    tbl = find_table(out, "Particulars")
    headers = [c.text.strip() for c in tbl.rows[0].cells]
    assert len(headers) == 3
    assert headers[1].startswith("YEAR ENDED")
    assert headers[2].startswith("YEAR ENDED")
    assert headers[1] != headers[2]


def test_lead_sentence_matches_the_table(master, generate):
    first_year_doc = generate(_first_year(master))
    text = all_text(first_year_doc)
    assert FIRST_YEAR_SENTENCE in text
    assert PREV_YEAR_SENTENCE not in text


def test_lead_sentence_unchanged_for_a_second_year_company(master, generate):
    text = all_text(generate(master))
    assert PREV_YEAR_SENTENCE in text
    assert FIRST_YEAR_SENTENCE not in text


def test_no_empty_year_ended_header_leaks_into_the_document(master, generate):
    """The old behaviour printed a bare 'YEAR ENDED' with no date."""
    out = generate(_first_year(master))
    assert "YEAR ENDED\n" not in all_text(out) + "\n"
    for line in all_text(out).splitlines():
        assert line.strip() != "YEAR ENDED"
