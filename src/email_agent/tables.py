"""Read spreadsheet values in memory without opening Excel or evaluating formulas."""

import csv
import re
from collections import Counter
from contextlib import closing
from datetime import date
from io import BytesIO, StringIO
from zipfile import ZipFile

from .mail import MailError

MAX_SHEETS = 16
MAX_ROWS = 25_000
MAX_COLS = 128
MAX_TEXT = 500_000
EXCEL = {".xlsx", ".xlsm", ".xls"}
STATUS_LABEL = re.compile(
    r"\b(status|state|stage|outcome|result|category|loan ap(?:pl?|l)ication)\b", re.IGNORECASE
)


def rust_available() -> bool:
    """Check for the optional binary binding without parsing a workbook."""
    try:
        import python_calamine  # noqa: F401
    except ImportError:
        return False
    return True


def _rust_rows(book, index):
    sheet = book.get_sheet_by_index(index, load_merged_cells=False)
    # iter_rows includes leading blank rows, but starts at the first used column.
    padding = [None] * min(sheet.start[1], MAX_COLS) if sheet.start else []
    rows = sheet.iter_rows(preserve_errors=True, empty_as_none=True)
    for row in rows:
        yield padding + row if padding else row


def _rust_sheets(data, suffix):
    import python_calamine as calamine

    # Calamine auto-detects other formats too. In particular, don't accept a
    # ZIP disguised as .xls, since it didn't go through Office archive checks.
    if suffix == ".xls":
        if not data.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
            raise MailError("Expected an XLS workbook.")
    else:
        with ZipFile(BytesIO(data)) as archive:
            archive.getinfo("xl/workbook.xml")
    with calamine.CalamineWorkbook.from_filelike(BytesIO(data)) as book:
        for index, sheet in enumerate(book.sheets_metadata):
            if sheet.typ != calamine.SheetTypeEnum.WorkSheet:
                continue
            visible = sheet.visible == calamine.SheetVisibleEnum.Visible
            yield sheet.name, _rust_rows(book, index) if visible else None


def _delimited(data, suffix):
    encoding = "utf-16" if data.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
    text = data.decode(encoding)
    if "\x00" in text:
        raise MailError("Expected a CSV or TSV file in UTF-8 or UTF-16 with a BOM.")
    delimiter = "\t"
    if suffix == ".csv":
        try:
            delimiter = csv.Sniffer().sniff(text[:4096], delimiters=",;\t").delimiter
        except csv.Error:
            delimiter = ","
    return csv.reader(StringIO(text, newline=""), delimiter=delimiter, strict=True)


def _xls_value(cell, datemode):
    """Normalize xlrd's numeric booleans, errors and time-only serials."""
    import xlrd

    if cell.ctype == xlrd.XL_CELL_DATE:
        value = xlrd.xldate_as_datetime(cell.value, datemode)
        return value.time() if 0 <= cell.value < 1 else value
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return xlrd.error_text_from_code.get(cell.value, "#N/A")
    return cell.value


def _sheets(data, suffix):
    if suffix in {".csv", ".tsv"}:
        yield suffix[1:].upper(), _delimited(data, suffix)
    elif suffix in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook

        book = load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
        try:
            for sheet in book.worksheets:
                if sheet.sheet_state != "visible":
                    yield sheet.title, None
                    continue
                # Some exporters give the entire grid as the used range, or only A1.
                sheet.reset_dimensions()
                yield sheet.title, sheet.iter_rows(values_only=True)
        finally:
            book.close()
    elif suffix == ".xls":
        import xlrd

        book = xlrd.open_workbook(file_contents=data, on_demand=True, logfile=StringIO())
        try:
            for index in range(book.nsheets):
                sheet = book.sheet_by_index(index)
                rows = (
                    [_xls_value(c, book.datemode) for c in sheet.row(i)] for i in range(sheet.nrows)
                )
                yield sheet.name, None if sheet.visibility else rows
                book.unload_sheet(index)
        finally:
            book.release_resources()
    else:
        raise MailError("Unsupported spreadsheet type.")


def _value(cell):
    if cell is None:
        return ""
    if type(cell) is date:
        # Match the midnight datetime returned by openpyxl for date-only cells.
        return f"{cell} 00:00:00"
    if isinstance(cell, float) and cell.is_integer():
        return str(int(cell))
    return " ".join(str(cell).split())


def _status_label(label):
    # A title such as "Loan status report" is not a status column.
    return (
        len(label) <= 60
        and STATUS_LABEL.search(label)
        and not re.search(
            r"\b(report|update|date|time|summary|id|no|number|reference|ref|code)\b|#",
            label,
            re.IGNORECASE,
        )
    )


class _SheetSummary:
    """Count statuses below potential headers without storing all the rows."""

    def __init__(self):
        self.rows = 0
        self.columns = 0
        self.headers = []

    def add(self, row):
        self.rows += 1
        self.columns = max(self.columns, len(row))
        for _, _, labels in self.headers:
            for col, label, counts in labels:
                if col < len(row) and row[col] != label and 0 < len(row[col]) <= 60:
                    counts[row[col]] += 1
        if self.rows <= 12:
            labels = [(n, v, Counter()) for n, v in enumerate(row) if _status_label(v)]
            if labels:
                self.headers.append((self.rows, sum(map(bool, row)) == 1, labels[:3]))

    def describe(self, name):
        stats = {"name": name, "nonempty_rows": self.rows}
        for header, single, labels in self.headers:
            if single and self.columns > 1:
                continue
            stats.setdefault("data_rows", self.rows - header)
            statuses = {}
            for col, label, counts in labels:
                if not counts:
                    continue
                if label in statuses:
                    label = f"{label} (column {col + 1})"
                statuses[label] = dict(counts.most_common(5))
            if statuses:
                stats["data_rows"] = self.rows - header
                stats["top_status_counts"] = statuses
                break
        count = stats.get("data_rows", self.rows)
        kind = "data" if "data_rows" in stats else "nonempty"
        description = f"{name} ({count:,} {kind} {'row' if count == 1 else 'rows'})"
        for label, top in stats.get("top_status_counts", {}).items():
            description += f". {label} — " + ", ".join(f"{k} ({v})" for k, v in top.items())
        if self.rows and "top_status_counts" not in stats:
            stats["columns"] = self.columns
            description += f", {self.columns} columns"
        return stats, description


def _extract(sheets):
    text = StringIO()
    text_truncated = False

    def write(line):
        nonlocal text_truncated
        remaining = MAX_TEXT - text.tell()
        text.write(line[:remaining])
        if len(line) > remaining:
            text_truncated = True

    results, highlights = [], []
    scanned = 0
    partial = False
    for index, (name, records) in enumerate(sheets):
        if index >= MAX_SHEETS or scanned >= MAX_ROWS:
            partial = True
            break
        if records is None:
            partial = True
            continue
        name = _value(name)[:128]
        write(f"[Sheet: {name}]\n")
        rows = _SheetSummary()
        last_row = 0
        for number, record in enumerate(records, 1):
            if not record:
                continue
            if len(record) > MAX_COLS and any(c not in (None, "") for c in record[MAX_COLS:]):
                partial = True
            values = []
            for cell in record[:MAX_COLS]:
                if isinstance(cell, str) and len(cell) > 32_767:
                    cell = cell[:32_767]
                    partial = True
                values.append(_value(cell))
            while values and not values[-1]:
                values.pop()
            if not values:
                continue
            # Count gaps within the data range but ignore empty, styled tails.
            if scanned + number > MAX_ROWS:
                partial = True
                last_row = MAX_ROWS - scanned
                break
            last_row = number
            if not text_truncated:
                write(f"Row {number}\t" + "\t".join(values) + "\n")
            rows.add(values)
        scanned += last_row
        stats, description = rows.describe(name)
        results.append(stats)
        highlights.append(description)
    summary = ". ".join(highlights) if highlights else "No visible sheets"
    if partial:
        summary = "Partial results. Hidden sheets or content beyond limits omitted. " + summary
    if text_truncated:
        summary = (
            f"Row text limited to {MAX_TEXT:,} characters. Counts use all scanned rows. " + summary
        )
    partial |= len(summary) > 2000
    return text.getvalue(), {
        "summary": summary[:2000],
        "truncated": partial or text_truncated,
        "text_truncated": text_truncated,
        "summary_truncated": partial,
        "sheets": results,
    }


def read_table(data: bytes, suffix: str, *, use_rust: bool = True) -> tuple[str, dict]:
    """Return numbered row text and a bounded summary of visible sheet values."""
    try:
        rust = use_rust and suffix in EXCEL and rust_available()
        reader = _rust_sheets if rust else _sheets
        with closing(reader(data, suffix)) as sheets:
            text, info = _extract(sheets)
        info["engine"] = "rust" if rust else "python"
        return text, info
    except MailError:
        raise
    except Exception:  # noqa: BLE001 - parsing errors may include private cell content
        raise MailError(
            "Could not read this spreadsheet. Check its format, encoding or protection."
        ) from None
