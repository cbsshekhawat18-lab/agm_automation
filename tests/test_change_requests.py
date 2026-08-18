"""Coverage for the requested input/output changes.

One test class per request so a failure names the change that regressed.
"""

import validate_master
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import load_workbook

from conftest import all_text, find_table, find_table_by_headers, paragraph_texts

DIRECTORS_LIST_HEADERS = ["S. No.", "DIN", "Name of Director",
                          "Date of Appointment", "Date of Cessation"]


# ---------------------------------------------------------------------------
# 1. Financials: nil figures print as 0.00, not a dash
# ---------------------------------------------------------------------------
class TestZeroFigures:
    def test_nil_figures_print_as_zero_decimal(self, master, generate):
        master.set_financial("Deferred Tax", current=0, previous=0)
        master.set_financial("Excess/short provision relating to earlier tax",
                             current=None, previous=None)
        tbl = find_table(generate(master), "Particulars")

        by_label = {r.cells[0].text.strip(): [c.text.strip() for c in r.cells[1:]]
                    for r in tbl.rows}
        assert by_label["Deferred Tax"] == ["0.00", "0.00"]
        assert by_label["Excess/short provision relating to earlier tax"] == ["0.00", "0.00"]

    def test_real_figures_are_untouched(self, master, generate):
        master.set_financial("Total Revenue", current=5000, previous=4500)
        tbl = find_table(generate(master), "Particulars")
        by_label = {r.cells[0].text.strip(): [c.text.strip() for c in r.cells[1:]]
                    for r in tbl.rows}
        assert by_label["Total Revenue"] == ["5,000.00", "4,500.00"]

    def test_prose_still_uses_a_dash_not_zero(self, master, generate):
        """fmt_num's default is unchanged — callers opt in explicitly."""
        from loader import fmt_num
        assert fmt_num(0) == "-"
        assert fmt_num(0, zero="0.00") == "0.00"

    def test_nil_revenue_reads_as_zero_in_section_19(self, master, generate):
        """Reported: '...revenue from operations of the company is Rs. -/-'."""
        master.set_financial("Total Revenue", current=0)
        master.set_financial("Total Expenses", current=989.03)
        text = all_text(generate(master))
        assert "Rs. -/-" not in text
        assert "revenue from operations of the company is Rs. 0.00/-" in text

    def test_nil_pat_reads_as_zero_in_state_of_affairs(self, master, generate):
        """§10 and §12 use the same 'Rs. {}/-' construction as §19."""
        for label in ("Total Revenue", "Total Expenses", "Current Tax",
                      "Deferred Tax", "Excess/short provision relating to earlier tax"):
            master.set_financial(label, current=0)
        text = all_text(generate(master))
        assert "Rs. -/-" not in text
        assert "Rs. 0.00/-" in text


# ---------------------------------------------------------------------------
# 2 + 3. Auditor tab: signatory status, tenure F.Y. range
# ---------------------------------------------------------------------------
class TestAuditorTabFields:
    def test_signatory_status_prints_on_consent_letter(self, master, generate):
        master.set_toggle("AuditorReappointment", "YES")
        master.set_kv("Auditor", "Auditor Signatory Status", "Proprietor")
        text = all_text(generate(master))
        assert "PROPRIETOR" in text
        assert "PARTNER/PROPRIETOR" not in text

    def test_partner_status_prints_as_partner(self, master, generate):
        master.set_toggle("AuditorReappointment", "YES")
        master.set_kv("Auditor", "Auditor Signatory Status", "Partner")
        assert "PARTNER" in all_text(generate(master))

    def test_blank_status_falls_back_to_old_wording(self, master, generate):
        master.set_toggle("AuditorReappointment", "YES")
        master.set_kv("Auditor", "Auditor Signatory Status", None)
        assert "PARTNER/PROPRIETOR" in all_text(generate(master))

    def test_tenure_range_drives_the_consent_letter(self, master, generate):
        master.set_toggle("AuditorReappointment", "YES")
        master.set_kv("Auditor", "Tenure of Appointment — From F.Y.", "2024-25")
        master.set_kv("Auditor", "Tenure of Appointment — To F.Y.", "2028-29")
        text = all_text(generate(master))
        assert "Financial Year 2024-25 to Financial Year 2028-29" in text

    def test_consent_letter_and_board_report_agree_on_the_range(self, master, generate):
        """The two used to derive the end year differently ('2030-31' vs
        '2030-2031'), so the same term read two ways in one document."""
        master.set_toggle("AuditorReappointment", "YES")
        master.set_kv("Auditor", "Tenure of Appointment — From F.Y.", "2026-27")
        master.set_kv("Auditor", "Tenure of Appointment — To F.Y.", "2030-31")
        text = all_text(generate(master))
        assert "2030-2031" not in text
        assert text.count("2030-31") >= 2

    def test_hold_office_sentence_uses_the_to_year(self, master, generate):
        master.set_kv("Auditor", "Tenure of Appointment — To F.Y.", "2030-31")
        assert "conclusion of Annual General Meeting held in F.Y. 2030-31" \
            in all_text(generate(master))

    def test_tenure_range_drives_the_board_report_term_phrase(self, master, generate):
        master.set_toggle("AuditorReappointment", "YES")
        master.set_kv("Auditor", "Tenure of Appointment — From F.Y.", "2024-25")
        master.set_kv("Auditor", "Tenure of Appointment — To F.Y.", "2028-29")
        assert "Financial Years i.e. 2024-25 to 2028-29" in all_text(generate(master))

    def test_blank_tenure_falls_back_to_derived_range(self, master, generate):
        """Older workbooks have no From/To columns — must still generate."""
        master.set_toggle("AuditorReappointment", "YES")
        master.set_kv("Auditor", "Tenure of Appointment — From F.Y.", None)
        master.set_kv("Auditor", "Tenure of Appointment — To F.Y.", None)
        assert "Financial Years" in all_text(generate(master))


# ---------------------------------------------------------------------------
# 4. Directors list: no "as on" cut-off
# ---------------------------------------------------------------------------
class TestDirectorsList:
    def test_heading_has_no_as_on_date(self, master, generate):
        paras = paragraph_texts(generate(master))
        assert "LIST OF DIRECTORS" in paras
        assert not any(p.startswith("LIST OF DIRECTORS AS ON") for p in paras)

    def test_director_appointed_after_fy_end_is_listed(self, master, generate):
        """The whole point: regularising someone appointed after 31 March."""
        wb = load_workbook(master.path)
        ws = wb["Directors"]
        r = 5
        while ws.cell(row=r, column=3).value:
            r += 1
        ws.cell(row=r, column=2).value = "10000009"
        ws.cell(row=r, column=3).value = "DIRECTOR LATE APPOINTEE"
        ws.cell(row=r, column=5).value = "15/06/2026"   # after 31/03/2026 FY end
        wb.save(master.path)

        out = generate(master)
        tbl = find_table_by_headers(out, DIRECTORS_LIST_HEADERS)
        assert tbl is not None, "List of Directors table not located"
        names = [row.cells[2].text.strip() for row in tbl.rows[1:]]
        assert "DIRECTOR LATE APPOINTEE" in names, names


# ---------------------------------------------------------------------------
# 5. RoC address heading
# ---------------------------------------------------------------------------
class TestRocAddressHeading:
    def test_address_label_is_present(self, master, generate):
        master.set_toggle("FirstDesignatedPersonDeclaration", "YES")
        master.set_kv("Company", "RoC Address (for Designated Person letter)",
                      "Sample Bhawan, Sample City - 999999")
        paras = paragraph_texts(generate(master))
        assert any(p.startswith("Address: ") and "Sample Bhawan" in p for p in paras)

    def test_blank_roc_address_still_prints_a_fill_in_rule(self, master, generate):
        master.set_toggle("FirstDesignatedPersonDeclaration", "YES")
        master.set_kv("Company", "RoC Address (for Designated Person letter)", None)
        paras = paragraph_texts(generate(master))
        assert any(p.startswith("Address: ") and "___" in p for p in paras)


# ---------------------------------------------------------------------------
# 6. Special business headings bold
# ---------------------------------------------------------------------------
class TestSpecialBusinessBold:
    def _special_item_paragraph(self, docx_path, fragment):
        for p in Document(docx_path).paragraphs:
            if fragment in p.text:
                return p
        return None

    def test_regularisation_item_heading_is_fully_bold(self, master, generate):
        master.set_toggle("RegulariseAdditionalDirector", "YES")
        p = self._special_item_paragraph(generate(master),
                                         "To regularize the appointment of")
        assert p is not None
        assert all(r.bold for r in p.runs if r.text.strip()), \
            [(r.text, r.bold) for r in p.runs]

    def test_rpt_item_heading_is_fully_bold(self, master, generate):
        master.set_toggle("RPT_Required", "YES")
        master.clear_rpt_rows()
        master.add_rpt_row(name="SAMPLE VENDOR PRIVATE LIMITED",
                           relationship="Common Directorship",
                           max_value="Rs. 5,00,000/-")
        p = self._special_item_paragraph(generate(master),
                                         "To approve the related party transactions")
        assert p is not None
        assert all(r.bold for r in p.runs if r.text.strip())


# ---------------------------------------------------------------------------
# 7. Auditor remarks: no blank rows
# ---------------------------------------------------------------------------
class TestAuditorRemarksRows:
    def _remarks_table(self, docx_path):
        return find_table(docx_path, "S. No.")

    def test_toggle_yes_but_no_rows_renders_no_empty_grid(self, master, generate):
        master.set_toggle("AuditorRemarks", "YES")
        out = generate(master)
        text = all_text(out)
        assert "there are no observations, qualifications" in text
        assert "The Board has duly examined the Statutory Auditors’ Report to the " \
               "financial statements, and accordingly have provided" not in text

    def test_one_row_per_remark(self, master, generate):
        wb = load_workbook(master.path)
        ws = wb["AuditorRemarks"]
        for i, (remark, comment) in enumerate([
            ("Remark one from the auditor", "Directors' comment one"),
            ("Remark two from the auditor", "Directors' comment two"),
        ], start=5):
            ws.cell(row=i, column=1).value = i - 4
            ws.cell(row=i, column=2).value = remark
            ws.cell(row=i, column=3).value = comment
        wb.save(master.path)
        master.set_toggle("AuditorRemarks", "YES")

        out = generate(master)
        tbl = None
        for t in Document(out).tables:
            if "qualifications, reservations" in t.rows[0].cells[1].text:
                tbl = t
                break
        assert tbl is not None
        assert len(tbl.rows) == 3, "header + exactly 2 remark rows"
        assert all(c.text.strip() for c in tbl.rows[1].cells)
        assert all(c.text.strip() for c in tbl.rows[2].cells)


# ---------------------------------------------------------------------------
# 8. List tables centred, prose tables not
# ---------------------------------------------------------------------------
class TestTableAlignment:
    def _body_alignments(self, tbl):
        out = []
        for row in tbl.rows[1:]:
            for cell in row.cells:
                for p in cell.paragraphs:
                    out.append(p.alignment)
        return out

    def test_shareholders_table_is_centred(self, master, generate):
        out = generate(master)
        tbl = find_table(out, "Sr. No.")
        assert tbl is not None
        aligns = self._body_alignments(tbl)
        assert aligns and all(a == WD_ALIGN_PARAGRAPH.CENTER for a in aligns)

    def test_directors_table_is_centred(self, master, generate):
        tbl = find_table_by_headers(generate(master), DIRECTORS_LIST_HEADERS)
        assert tbl is not None, "List of Directors table not located"
        assert all(a == WD_ALIGN_PARAGRAPH.CENTER for a in self._body_alignments(tbl))

    def test_centred_cells_are_vertically_centred_too(self, master, generate):
        tbl = find_table(generate(master), "Sr. No.")
        verticals = [c.vertical_alignment for r in tbl.rows[1:] for c in r.cells]
        assert all(v == WD_ALIGN_VERTICAL.CENTER for v in verticals)

    def test_prose_table_stays_justified(self, master, generate):
        """The §186 Particulars/Details table carries long prose — not centred."""
        tbl = find_table_by_headers(generate(master), ["S. No.", "Particulars", "Details"])
        assert tbl is not None, "§186 table not located"
        aligns = self._body_alignments(tbl)
        assert aligns
        assert all(a == WD_ALIGN_PARAGRAPH.JUSTIFY for a in aligns)

    def test_auditor_remarks_table_stays_justified(self, master, generate):
        wb = load_workbook(master.path)
        ws = wb["AuditorRemarks"]
        ws.cell(row=5, column=1).value = 1
        ws.cell(row=5, column=2).value = "A long auditor remark that wraps across lines."
        ws.cell(row=5, column=3).value = "A long directors' comment that also wraps."
        wb.save(master.path)
        master.set_toggle("AuditorRemarks", "YES")

        out = generate(master)
        tbl = next((t for t in Document(out).tables
                    if "qualifications, reservations" in t.rows[0].cells[1].text), None)
        assert tbl is not None
        aligns = self._body_alignments(tbl)
        assert aligns
        assert all(a == WD_ALIGN_PARAGRAPH.JUSTIFY for a in aligns)


# ---------------------------------------------------------------------------
# 9. Board report headings justified
# ---------------------------------------------------------------------------
class TestHeadingJustification:
    def test_numbered_headings_are_justified(self, master, generate):
        doc = Document(generate(master))
        headings = [p for p in doc.paragraphs
                    if p.text.strip().startswith(("13. ", "23. ", "1. "))
                    and p.runs and p.runs[0].bold]
        assert headings, "no numbered DR headings found"
        for p in headings:
            assert p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY, p.text[:60]

    def test_lettered_headings_are_justified(self, master, generate):
        doc = Document(generate(master))
        lettered = [p for p in doc.paragraphs
                    if p.text.strip().startswith(("4) ", "6) "))
                    and p.runs and p.runs[0].bold]
        assert lettered
        for p in lettered:
            assert p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY, p.text[:60]


# ---------------------------------------------------------------------------
# 10. Shareholders Excel in MGT-7A format
# ---------------------------------------------------------------------------
class TestShareholdersExcel:
    def _build(self, master, tmp_path):
        from gen_final_set import build_shareholders_excel
        from loader import load_master
        out = tmp_path / "List_of_Shareholders.xlsx"
        build_shareholders_excel(load_master(master.path), str(out))
        return str(out)

    @staticmethod
    def _header_row(ws):
        """Row holding 'Sr. No.' — the sheet has a letterhead above it."""
        for r in range(1, ws.max_row + 1):
            if str(ws.cell(row=r, column=1).value or "").strip() == "Sr. No.":
                return r
        raise AssertionError("header row not found")

    @staticmethod
    def _sheet_text(ws):
        return "\n".join(str(c.value) for row in ws.iter_rows() for c in row
                          if c.value is not None)

    def test_headers_match_the_mgt7a_sheet(self, master, tmp_path):
        from gen_final_set import MGT7A_SHAREHOLDER_HEADERS
        ws = load_workbook(self._build(master, tmp_path))["Shareholders"]
        hdr_row = self._header_row(ws)
        hdr = [ws.cell(row=hdr_row, column=i).value
               for i in range(1, len(MGT7A_SHAREHOLDER_HEADERS) + 1)]
        assert hdr == MGT7A_SHAREHOLDER_HEADERS
        assert hdr[-1] == "Total amount of securities held (in INR)"

    def test_one_row_per_shareholder_plus_totals(self, master, tmp_path):
        from loader import load_master
        n = len(load_master(master.path)["shareholders"])
        ws = load_workbook(self._build(master, tmp_path))["Shareholders"]
        first = self._header_row(ws) + 1
        used = [r for r in range(first, ws.max_row + 1) if ws.cell(row=r, column=5).value]
        assert len(used) == n + 1          # shareholders + Total row
        assert ws.cell(row=first + n, column=5).value == "Total"

    def test_excel_and_word_carry_the_same_rows(self, master, generate, tmp_path):
        ws = load_workbook(self._build(master, tmp_path))["Shareholders"]
        first = self._header_row(ws) + 1
        xl_names = [ws.cell(row=r, column=5).value for r in range(first, ws.max_row + 1)
                    if ws.cell(row=r, column=5).value]
        tbl = find_table(generate(master), "Sr. No.")
        doc_names = [r.cells[4].text.strip() for r in tbl.rows[1:]]
        assert xl_names == doc_names

    def test_sheet_carries_the_full_company_letterhead(self, master, tmp_path):
        """Same identity block the .docx letterhead prints."""
        from loader import load_master
        co = load_master(master.path)["company"]
        ws = load_workbook(self._build(master, tmp_path))["Shareholders"]
        text = self._sheet_text(ws)
        assert co["name"] in text
        assert f"CIN: {co['cin']}" in text
        assert f"Reg. office: {co['address']}" in text
        assert f"E-mail: {co['email']}" in text
        assert f"Contact No. {co['phone']}" in text

    def test_letterhead_sits_above_the_header_row(self, master, tmp_path):
        from loader import load_master
        co = load_master(master.path)["company"]
        ws = load_workbook(self._build(master, tmp_path))["Shareholders"]
        hdr_row = self._header_row(ws)
        assert ws.cell(row=1, column=1).value == co["name"]
        above = "\n".join(str(ws.cell(row=r, column=1).value)
                           for r in range(1, hdr_row))
        assert "MGT-7A" in above
        assert hdr_row > 5, "letterhead should occupy the rows above the table"

    def test_website_line_only_when_the_company_has_one(self, master, tmp_path):
        master.set_kv("Company", "Website (optional)", "www.example-sample.com")
        ws = load_workbook(self._build(master, tmp_path))["Shareholders"]
        assert "Website: www.example-sample.com" in self._sheet_text(ws)

        master.set_kv("Company", "Website (optional)", None)
        ws2 = load_workbook(self._build(master, tmp_path))["Shareholders"]
        assert "Website:" not in self._sheet_text(ws2)

    def test_companion_filename_tracks_the_docx(self):
        import app_main
        got = app_main._shareholders_xlsx_path(
            "/x/output/Final_Set_2026-09-30_15-04-12_IST.docx")
        assert got.endswith("List_of_Shareholders_2026-09-30_15-04-12_IST.xlsx")


# ---------------------------------------------------------------------------
# 11. DR §4 Auditors renders without a re-appointment
# ---------------------------------------------------------------------------
SECTION_139 = "Pursuant to the provisions of Section 139 of Companies Act, 2013"
REAPPOINT = "will be proposed to be re-appointed as the Statutory Auditors"
CERTIFICATE = "The Company has received a certificate from the said Auditors"


class TestAuditorSectionAlwaysRenders:
    def test_section_139_para_renders_with_reappointment_off(self, master, generate):
        master.set_toggle("AuditorReappointment", "NO")
        master.set_toggle("AuditorReportInDirReport", "NO")
        text = all_text(generate(master))
        assert SECTION_139 in text
        assert CERTIFICATE in text
        assert REAPPOINT not in text

    def test_blank_toggle_cell_behaves_like_no(self, master, generate):
        """The reported case: the toggle cell was left empty, not 'NO'."""
        master.set_toggle("AuditorReappointment", None)
        master.set_toggle("AuditorReportInDirReport", None)
        text = all_text(generate(master))
        assert SECTION_139 in text
        assert REAPPOINT not in text

    def test_auditor_name_and_frn_appear_without_reappointment(self, master, generate):
        from loader import load_master
        master.set_toggle("AuditorReappointment", "NO")
        aud = load_master(master.path)["auditor"]
        text = all_text(generate(master))
        assert aud["firm_name"] in text
        assert aud["frn"] in text

    def test_reappointment_para_returns_when_toggle_is_yes(self, master, generate):
        master.set_toggle("AuditorReappointment", "YES")
        text = all_text(generate(master))
        assert SECTION_139 in text
        assert REAPPOINT in text
        assert CERTIFICATE in text

    def test_certificate_sentence_appears_exactly_once(self, master, generate):
        master.set_toggle("AuditorReappointment", "YES")
        assert all_text(generate(master)).count(CERTIFICATE) == 1

    def test_auditor_identity_is_required_even_without_reappointment(self, master):
        master.set_toggle("AuditorReappointment", "NO")
        master.set_toggle("AuditorReportInDirReport", "NO")
        master.set_kv("Auditor", "Auditor Firm Name", None)
        errors = validate_master.validate_report(master.path)["errors"]
        assert any(e["tab"] == "Auditor" and e["label"] == "Auditor Firm Name"
                   for e in errors), errors

    def test_reappointment_only_fields_stay_optional(self, master):
        """Partner name feeds the consent letter, which isn't being produced."""
        master.set_toggle("AuditorReappointment", "NO")
        master.set_toggle("AuditorReportInDirReport", "NO")
        master.set_kv("Auditor", "Auditor Partner Name", None)
        errors = validate_master.validate_report(master.path)["errors"]
        assert not any(e["label"] == "Auditor Partner Name" for e in errors)

    def test_all_auditor_fields_required_when_reappointing(self, master):
        master.set_toggle("AuditorReappointment", "YES")
        master.set_kv("Auditor", "Auditor Partner Name", None)
        errors = validate_master.validate_report(master.path)["errors"]
        assert any(e["label"] == "Auditor Partner Name" for e in errors)
