from datetime import date, datetime, time
from io import BytesIO

import pytest
from openpyxl import Workbook

from email_agent import tables
from email_agent.mail import MailError


def _workbook_bytes(book):
    data = BytesIO()
    book.save(data)
    book.close()
    return data.getvalue()


def _assert_excel_parity(data, suffix=".xlsx"):
    text, info = tables.read_table(data, suffix, use_rust=False)
    assert info["engine"] == "python"
    if tables.rust_available():
        rust_text, rust_info = tables.read_table(data, suffix)
        assert rust_text == text
        assert rust_info == {**info, "engine": "rust"}
    return text, info


def test_excel_visible_rows_and_no_formula_execution():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Orders"
    sheet.append(["Loan status report"])
    sheet.append(["Order", "Status", "Calculated"])
    sheet.append([1, "Pending", '=CONCAT("private","formula")'])
    sheet.append([])
    sheet.append([2, "Released"])
    sheet.append([3, "Pending"])
    hidden = workbook.create_sheet("Internal")
    hidden.sheet_state = "hidden"
    hidden.append(["private notes"])
    text, info = _assert_excel_parity(_workbook_bytes(workbook))
    assert "[Sheet: Orders]" in text and "Row 5\t2\tReleased" in text
    assert "private" not in text and "CONCAT" not in text
    assert "Internal" not in text and "private" not in info["summary"]
    assert info["truncated"]
    assert [s["name"] for s in info["sheets"]] == ["Orders"]
    assert info["sheets"][0]["data_rows"] == 3
    counts = info["sheets"][0]["top_status_counts"]
    assert counts == {"Status": {"Pending": 2, "Released": 1}}


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm"])
def test_excel_offsets_formats_and_empty_sheets(suffix):
    book = Workbook()
    sheet = book.active
    sheet["B4"] = "Placed"
    sheet["C4"] = "Status"
    sheet["B6"] = date(2024, 1, 1)
    sheet["C6"] = "Done"
    sheet["D6"] = time(12, 30)
    sheet["E6"] = datetime(2024, 1, 1, 13, 15, 5)
    sheet["F6"] = True
    sheet["G6"] = "#N/A"
    book.create_sheet("Empty")
    hidden = book.create_sheet("Restricted")
    hidden.sheet_state = "veryHidden"
    hidden.append(["secret"])
    text, info = _assert_excel_parity(_workbook_bytes(book), suffix)
    assert "Row 4\t\tPlaced\tStatus\n" in text
    assert "Row 6\t\t2024-01-01 00:00:00\tDone\t12:30:00\t2024-01-01 13:15:05\tTrue\t#N/A" in text
    assert "secret" not in text and "Restricted" not in info["summary"]
    assert info["summary_truncated"] and not info["text_truncated"]
    assert info["sheets"][1] == {"name": "Empty", "nonempty_rows": 0}


def test_excel_counts_continue_past_text_cap_and_ignore_styled_tail():
    book = Workbook()
    sheet = book.active
    sheet.append(["Region", "Order No", "Date", "Loan Aplication"])
    for i in range(16_000):
        # A missing order identifier does not make a data row empty.
        sheet.append(
            ["Example region", None if i < 100 else i, 45292, "Pending" if i == 15_999 else "Done"]
        )
    sheet["L1048576"].number_format = "@"
    next_sheet = book.create_sheet("Returns")
    next_sheet.append(["Order", "State"])
    next_sheet.append([1, "Returned"])
    text, info = _assert_excel_parity(_workbook_bytes(book))
    assert len(text) == tables.MAX_TEXT and "Pending" not in text
    assert info["truncated"] and info["text_truncated"] and not info["summary_truncated"]
    assert "16,000 data rows" in info["summary"] and "Pending (1)" in info["summary"]
    first, second = info["sheets"]
    assert first["nonempty_rows"] == 16_001 and first["data_rows"] == 16_000
    assert first["top_status_counts"] == {"Loan Aplication": {"Done": 15_999, "Pending": 1}}
    assert second["top_status_counts"] == {"State": {"Returned": 1}}


def test_excel_global_row_budget_applies_after_text_limit(monkeypatch):
    monkeypatch.setattr(tables, "MAX_ROWS", 5)
    monkeypatch.setattr(tables, "MAX_TEXT", 10)
    book = Workbook()
    for sheet in [book.active, book.create_sheet("More")]:
        sheet.append(["Order", "Result"])
        sheet.append([1, "Approved"])
        sheet.append([2, "Pending"])
    text, info = _assert_excel_parity(_workbook_bytes(book))
    assert len(text) == 10 and info["summary_truncated"] and info["text_truncated"]
    assert [s["data_rows"] for s in info["sheets"]] == [2, 1]
    assert info["sheets"][1]["top_status_counts"] == {"Result": {"Approved": 1}}


def test_missing_calamine_uses_python(monkeypatch):
    monkeypatch.setattr(tables, "rust_available", lambda: False)
    book = Workbook()
    book.active.append(["Cell"])
    text, info = tables.read_table(_workbook_bytes(book), ".xlsx")
    assert info["engine"] == "python" and "Row 1\tCell" in text


def test_rust_parser_failure_does_not_retry_with_python(monkeypatch):
    def broken(*args):
        raise ValueError("sensitive spreadsheet details")

    monkeypatch.setattr(tables, "rust_available", lambda: True)
    monkeypatch.setattr(tables, "_rust_sheets", broken)
    monkeypatch.setattr(tables, "_sheets", lambda *args: pytest.fail("unexpected fallback"))
    with pytest.raises(MailError) as error:
        tables.read_table(b"test", ".xls")
    assert "sensitive" not in str(error.value)


def test_zip_cannot_bypass_office_preflight_with_xls_suffix():
    with pytest.raises(MailError):
        tables.read_table(_workbook_bytes(Workbook()), ".xls")


def test_csv_quoted_fields_and_status_frequency():
    data = 'Item;Status\n"One; two";Approved\n"Three\nfour";Approved\nFive;Rejected\n'
    text, info = tables.read_table(data.encode("utf-8-sig"), ".csv")
    assert "One; two\tApproved" in text and "Three four\tApproved" in text
    assert info["sheets"][0]["top_status_counts"] == {"Status": {"Approved": 2, "Rejected": 1}}
    assert not info["truncated"]


def test_utf16_tsv():
    text, info = tables.read_table("Item\tOutcome\n제품\tPending\n".encode("utf-16"), ".tsv")
    assert "제품\tPending" in text
    assert info["sheets"][0]["top_status_counts"] == {"Outcome": {"Pending": 1}}


@pytest.mark.parametrize("label", ["ID", "No.", "Number", "Reference"])
def test_application_identifiers_are_not_statuses(label):
    data = f"Loan Application {label},Status\nABC123,Pending\nDEF456,Approved\n"
    _, info = tables.read_table(data.encode(), ".csv")
    assert info["sheets"][0]["top_status_counts"] == {"Status": {"Pending": 1, "Approved": 1}}
    assert "ABC123" not in info["summary"]


@pytest.mark.parametrize("label", ["Loan Application", "Loan Aplication", "Loan Appication"])
def test_application_status_header_variants(label):
    _, info = tables.read_table(f"Order,{label}\n1,Approved\n".encode(), ".csv")
    assert info["sheets"][0]["top_status_counts"] == {label: {"Approved": 1}}


def test_headerless_rows_are_not_included_in_summary():
    text, info = tables.read_table(b"private-record,12345\nsecond,23456", ".csv")
    assert "private-record" in text
    assert "private-record" not in info["summary"]


def test_limits_flag_partial_counts_and_text(monkeypatch):
    data = b"Item,Status,Internal\nOne,Done,hidden\nTwo,Pending,hidden\n"
    monkeypatch.setattr(tables, "MAX_ROWS", 2)
    monkeypatch.setattr(tables, "MAX_COLS", 2)
    text, info = tables.read_table(data, ".csv")
    assert "hidden" not in text and "Pending" not in text
    assert info["truncated"] and info["sheets"][0]["top_status_counts"] == {"Status": {"Done": 1}}
    monkeypatch.setattr(tables, "MAX_TEXT", 15)
    text, info = tables.read_table(data, ".csv")
    assert len(text) <= 15 and info["truncated"]


@pytest.mark.parametrize("suffix", [".xlsx", ".xls", ".csv", ".tsv"])
def test_invalid_table_is_rejected_without_echoing_input(suffix):
    with pytest.raises(MailError) as error:
        tables.read_table(b"private\x00invalid", suffix)
    assert "private" not in str(error.value)
