"""Form AOC-2 must appear only when the Director's Report actually annexes it.

Reported bug: with Toggles!RPT_Required = NO and a blank RelatedParty tab the
Final Set still carried a bare "FORM NO. AOC-2" page, contradicting DR §28(6)
which had already stated the Company entered into no related-party contracts.
"""

from conftest import all_text, paragraph_texts

AOC2_HEADING = "FORM NO. AOC-2"
DR_NO_RPT = "did not enter into any contracts or arrangements with its related parties"
DR_ANNEXED = "Annexure-A"


def _has_aoc2(docx_path):
    return any(p.strip() == AOC2_HEADING for p in paragraph_texts(docx_path))


# ---------------------------------------------------------------------------
# The reported bug
# ---------------------------------------------------------------------------
def test_no_aoc2_when_toggle_off_and_tab_blank(master, generate):
    """RPT_Required = NO + blank RelatedParty -> no AOC-2 page at all."""
    master.set_toggle("RPT_Required", "NO")
    master.clear_rpt_rows()
    out = generate(master)

    assert not _has_aoc2(out)
    text = all_text(out)
    assert DR_NO_RPT in text
    assert DR_ANNEXED not in text


def test_no_aoc2_when_toggle_yes_but_tab_blank(master, generate):
    """A stray YES with nothing on the RelatedParty tab must not conjure a
    blank form either — there is no transaction to disclose."""
    master.set_toggle("RPT_Required", "YES")
    master.clear_rpt_rows()
    out = generate(master)

    assert not _has_aoc2(out)
    assert DR_NO_RPT in all_text(out)


def test_no_aoc2_when_rows_exist_but_carry_no_values(master, generate):
    """A named party with neither Salient Terms (col H) nor Max Aggregate Value
    (col I) is an unfinished row — nothing to disclose, nothing to approve."""
    master.set_toggle("RPT_Required", "YES")
    master.clear_rpt_rows()
    master.add_rpt_row(name="SAMPLE VENDOR PRIVATE LIMITED",
                       relationship="Common Directorship")
    out = generate(master)

    assert not _has_aoc2(out)
    assert DR_NO_RPT in all_text(out)


# ---------------------------------------------------------------------------
# The cases that must keep working
# ---------------------------------------------------------------------------
def test_aoc2_present_for_a_transaction_during_the_year(master, generate):
    """Salient Terms filled = a transaction happened = AOC-2 lists it."""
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
    out = generate(master)

    assert _has_aoc2(out)
    text = all_text(out)
    assert DR_ANNEXED in text
    assert DR_NO_RPT not in text
    assert "SAMPLE VENDOR PRIVATE LIMITED" in text


def test_aoc2_present_when_only_a_value_cap_is_put_to_members(master, generate):
    """Max Aggregate Value alone drives a §188 resolution. DR §28(6) still says
    'Annexure-A', so the AOC-2 page must be there — with a zero count."""
    master.set_toggle("RPT_Required", "YES")
    master.clear_rpt_rows()
    master.add_rpt_row(
        pan_cin="AAACS0000A",
        name="SAMPLE VENDOR PRIVATE LIMITED",
        related_director="DIRECTOR ONE",
        relationship="Common Directorship",
        nature_of_contract="Purchase of goods",
        duration="Three years",
        max_value="Rs. 50,00,000/- per annum",
    )
    out = generate(master)

    assert _has_aoc2(out)
    assert DR_ANNEXED in all_text(out)


def test_report_and_annexure_never_disagree(master, generate):
    """The invariant behind the fix: the AOC-2 page exists if and only if the
    Director's Report says an AOC-2 is annexed."""
    cases = [
        ("off-blank", "NO", None),
        ("on-blank", "YES", None),
        ("on-salient", "YES", {"salient_terms": "Rs. 1,00,000/-"}),
        ("on-maxvalue", "YES", {"max_value": "Rs. 5,00,000/-"}),
    ]
    for label, toggle, row in cases:
        master.set_toggle("RPT_Required", toggle)
        master.clear_rpt_rows()
        if row:
            master.add_rpt_row(name="SAMPLE VENDOR PRIVATE LIMITED",
                               relationship="Common Directorship", **row)
        out = generate(master)
        text = all_text(out)
        assert _has_aoc2(out) == (DR_ANNEXED in text), f"mismatch for case {label}"
        assert (DR_NO_RPT in text) != (DR_ANNEXED in text), f"both/neither branch for {label}"


def test_dropping_aoc2_does_not_disturb_the_rest_of_the_set(master, generate):
    """Skipping the AOC-2 page must not swallow any following section."""
    master.set_toggle("RPT_Required", "NO")
    master.clear_rpt_rows()
    out = generate(master)

    text = all_text(out)
    for heading in ("NOTICE", "DIRECTOR’S REPORT", "TYPE OF SHARES: EQUITY"):
        assert heading in text
    assert "LIST OF SHAREHOLDERS AS ON" in text
