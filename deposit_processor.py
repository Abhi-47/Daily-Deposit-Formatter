"""Core parsing, narration builder, and Excel denomination sheet exporter for Daily Deposit Formatter.

Built by Abhishek Shevante(AK-47).
Reuses the battle-tested raw report parser from Collection Report Processor (self-contained copy).
"""

from __future__ import annotations

import csv
import html
import os
import re
import tempfile
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Iterable, Optional
from xml.etree import ElementTree as ET

from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.worksheet import Worksheet


DENOMINATIONS = [500, 200, 100, 50, 20, 10, 5, 2, 1]


# ---------------------------------------------------------------------------
# Indian currency words (UPPERCASE, e.g. "TWO LAKH TWENTY TWO THOUSAND...")
# ---------------------------------------------------------------------------

_ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen",
]
_TENS = [
    "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety",
]


def _two_digits(n: int) -> str:
    if n < 20:
        return _ONES[n]
    tens, ones = divmod(n, 10)
    return _TENS[tens] + (f" {_ONES[ones]}" if ones else "")


def _three_digits(n: int) -> str:
    hundreds, rem = divmod(n, 100)
    parts: list[str] = []
    if hundreds:
        parts.append(f"{_ONES[hundreds]} Hundred")
    if rem:
        parts.append(_two_digits(rem))
    return " ".join(parts)


def int_to_indian_words(n: int) -> str:
    if n == 0:
        return "Zero"
    parts: list[str] = []
    if n < 0:
        parts.append("Minus")
        n = -n
    crore, n = divmod(n, 10_000_000)
    lakh, n = divmod(n, 100_000)
    thousand, n = divmod(n, 1_000)
    if crore:
        parts.append(f"{int_to_indian_words(crore)} Crore")
    if lakh:
        parts.append(f"{_two_digits(lakh)} Lakh")
    if thousand:
        parts.append(f"{_two_digits(thousand)} Thousand")
    if n:
        parts.append(_three_digits(n))
    return " ".join(parts)


def amount_to_words_upper(amount: float | int | Decimal) -> str:
    """Return e.g. 'ONE LAKH THIRTY TWO THOUSAND SEVENTY TWO ONLY' (no brackets, no RUPEES, no $)."""
    try:
        dec = Decimal(str(amount)).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError):
        dec = Decimal("0.00")
    neg = dec < 0
    dec = abs(dec)
    rupees = int(dec)
    paise = int((dec - rupees) * 100)
    prefix = "MINUS " if neg else ""
    words = int_to_indian_words(rupees)
    if paise:
        return f"{prefix}{words} AND {int_to_indian_words(paise)} PAISE ONLY".upper()
    return f"{prefix}{words} ONLY".upper()


# ---------------------------------------------------------------------------
# Raw Collection Report Parsing (HTML-XLS, binary XLS, XLSX, CSV)
# ---------------------------------------------------------------------------

def _clean_text(val: object) -> str:
    if val is None:
        return ""
    s = html.unescape(str(val)).replace("\xa0", " ").replace("\u200b", "")
    return " ".join(s.split())


def _clean_id(val: object) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return html.unescape(str(val)).replace("\xa0", " ").replace("\u200b", "").strip()


def _parse_amount(val: object) -> float:
    s = _clean_text(val).replace(",", "").replace("₹", "").replace("Rs.", "").replace("Rs", "").strip()
    if not s or s in {"-", "--"}:
        return 0.0
    try:
        return float(s)
    except ValueError:
        m = re.search(r"-?\d+(?:\.\d+)?", s)
        return float(m.group(0)) if m else 0.0


def _norm_header(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", _clean_text(text).lower()).strip()


def _receipt_sort_key(rec: str) -> tuple[int, int, str]:
    s = _clean_id(rec)
    if s.isdigit():
        return (0, int(s), s)
    m = re.search(r"\d+", s)
    if m:
        return (1, int(m.group(0)), s)
    return (2, 0, s.lower())


def is_cash_ledger(name: str) -> bool:
    return "cash" in _clean_text(name).lower()


def is_phonepe_ledger(name: str) -> bool:
    low = _clean_text(name).lower()
    return any(k in low for k in ("phonepe", "phone pe", "phone pay", "upi", "gpay"))


def short_co_label(co_name: str) -> str:
    """First name nicely formatted for compact denomination block headers (e.g. 'ADINATH')."""
    parts = _clean_text(co_name).split()
    return parts[0] if parts else "CO"


@dataclass
class CollectionRecord:
    recovery_date: str
    co_name: str
    total_amount: float
    receipt_number: str
    ledger_name: str
    transaction_mode: str = ""
    member_name: str = ""


def _date_sort_key(date_str: str) -> tuple[int, str]:
    s = _clean_text(date_str)
    for fmt in ("%d %b %Y", "%d-%b-%y", "%d-%b-%Y", "%d %B %Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return (0, datetime.strptime(s, fmt).strftime("%Y%m%d"))
        except ValueError:
            continue
    return (1, s.lower())


@dataclass
class ParsedReport:
    source_path: str
    branch_name: str = "BEED"
    edc: str = ""
    from_date: str = ""
    to_date: str = ""
    source_format: str = "unknown"
    records: list[CollectionRecord] = field(default_factory=list)

    @property
    def co_names(self) -> list[str]:
        return sorted({r.co_name for r in self.records if r.co_name})

    @property
    def recovery_dates(self) -> list[str]:
        return sorted({r.recovery_date for r in self.records if r.recovery_date}, key=_date_sort_key)

    def filter_by_date(self, date_str: str) -> "ParsedReport":
        recs = [r for r in self.records if r.recovery_date == date_str]
        return ParsedReport(
            source_path=self.source_path,
            branch_name=self.branch_name,
            edc=self.edc,
            from_date=date_str,
            to_date=date_str,
            source_format=self.source_format,
            records=recs,
        )

    @property
    def cash_records(self) -> list[CollectionRecord]:
        return [r for r in self.records if is_cash_ledger(r.ledger_name)]

    @property
    def phonepe_records(self) -> list[CollectionRecord]:
        return [r for r in self.records if not is_cash_ledger(r.ledger_name) and is_phonepe_ledger(r.ledger_name)]

    @property
    def other_records(self) -> list[CollectionRecord]:
        return [r for r in self.records if not is_cash_ledger(r.ledger_name) and not is_phonepe_ledger(r.ledger_name)]

    @property
    def cash_total(self) -> float:
        return round(sum(r.total_amount for r in self.cash_records), 2)

    @property
    def phonepe_total(self) -> float:
        return round(sum(r.total_amount for r in self.phonepe_records), 2)

    @property
    def cash_receipts(self) -> list[str]:
        return sorted({r.receipt_number for r in self.cash_records if r.receipt_number}, key=_receipt_sort_key)

    @property
    def phonepe_receipts(self) -> list[str]:
        return sorted({r.receipt_number for r in self.phonepe_records if r.receipt_number}, key=_receipt_sort_key)

    def co_cash_total(self, co_name: str) -> float:
        return round(sum(r.total_amount for r in self.cash_records if r.co_name == co_name), 2)

    def co_phonepe_total(self, co_name: str) -> float:
        return round(sum(r.total_amount for r in self.phonepe_records if r.co_name == co_name), 2)

    def co_cash_receipts(self, co_name: str) -> list[str]:
        return sorted(
            {r.receipt_number for r in self.cash_records if r.co_name == co_name and r.receipt_number},
            key=_receipt_sort_key,
        )


_HEADER_ALIASES = {
    "recovery_date": ["recovery date", "rec date", "collection date", "date"],
    "co_name": ["co name", "co", "credit officer", "field officer", "staff name", "officer name"],
    "member_name": ["member name", "client name", "customer name", "borrower name", "member"],
    "total_amount": ["total collection amount", "total collection", "total amount", "collection amount", "amount"],
    "receipt_number": ["receipt number", "receipt no", "rcpt no", "voucher no"],
    "transaction_mode": ["transaction mode", "trans mode", "payment mode", "mode"],
    "ledger_name": ["ledger name", "ledger", "bank cash ledger", "account head"],
}


def _map_columns(header_row: list[str]) -> dict[str, int]:
    col_map: dict[str, int] = {}
    normed = [_norm_header(c) for c in header_row]
    for key, aliases in _HEADER_ALIASES.items():
        for alias in aliases:
            for idx, h in enumerate(normed):
                if h == alias and idx not in col_map.values():
                    col_map[key] = idx
                    break
            if key in col_map:
                break
    for key, aliases in _HEADER_ALIASES.items():
        if key in col_map:
            continue
        for alias in aliases:
            for idx, h in enumerate(normed):
                if alias and alias in h and idx not in col_map.values():
                    col_map[key] = idx
                    break
            if key in col_map:
                break
    return col_map


def _read_html_table_rows(raw_bytes: bytes) -> list[list[str]]:
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")
    soup = BeautifulSoup(text, "html.parser")
    tables = soup.find_all("table")
    if not tables:
        return []
    table = max(tables, key=lambda t: len(t.find_all("tr")))
    rows: list[list[str]] = []
    for tr in table.find_all("tr"):
        cells = tr.find_all(["td", "th"])
        if cells:
            rows.append([c.get_text(separator=" ", strip=False).replace("\xa0", " ").strip() for c in cells])
    return rows


def _read_xlsx_rows(path: str) -> list[list[object]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        return [[("" if v is None else v) for v in r] for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def _read_xls_binary_rows(path: str) -> list[list[object]]:
    import xlrd
    book = xlrd.open_workbook(path)
    sheet = book.sheet_by_index(0)
    rows: list[list[object]] = []
    for r in range(sheet.nrows):
        row: list[object] = []
        for c in range(sheet.ncols):
            cell = sheet.cell(r, c)
            if cell.ctype == xlrd.XL_CELL_DATE:
                row.append(xlrd.xldate_as_datetime(cell.value, book.datemode).strftime("%d %b %Y"))
            elif cell.ctype == xlrd.XL_CELL_NUMBER:
                row.append(int(cell.value) if float(cell.value).is_integer() else cell.value)
            else:
                row.append(str(cell.value))
        rows.append(row)
    return rows


def _read_csv_rows(raw_bytes: bytes) -> list[list[str]]:
    text = raw_bytes.decode("utf-8-sig", errors="replace")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",\t;|")
    except csv.Error:
        dialect = csv.excel
    return list(csv.reader(text.splitlines(), dialect=dialect))


def _looks_like_html(head: bytes) -> bool:
    low = head.lstrip().lower()
    return any(tag in low for tag in (b"<table", b"<html", b"<!doctype html", b"<tr", b"<meta", b"<body"))


def parse_raw_file(file_path: str) -> ParsedReport:
    path = Path(file_path)
    if not path.is_file():
        raise FileNotFoundError(f"File not found: {file_path}")
    raw_bytes = path.read_bytes()
    head = raw_bytes[:2048]
    ext = path.suffix.lower()

    if head.startswith(b"PK\x03\x04"):
        fmt, rows = "xlsx", _read_xlsx_rows(str(path))
    elif _looks_like_html(head) or ext in (".html", ".htm"):
        fmt, rows = "html_xls", _read_html_table_rows(raw_bytes)
    elif head.startswith(b"\xd0\xcf\x11\xe0"):
        fmt, rows = "binary_xls", _read_xls_binary_rows(str(path))
    elif ext in (".csv", ".tsv", ".txt"):
        fmt, rows = "csv", _read_csv_rows(raw_bytes)
    else:
        html_rows = _read_html_table_rows(raw_bytes)
        fmt, rows = ("html_xls", html_rows) if html_rows else ("csv", _read_csv_rows(raw_bytes))

    if not rows:
        raise ValueError("No table rows could be read from the selected file.")

    header_idx, col_map, best_score = -1, {}, 0
    for idx, r in enumerate(rows[:25]):
        m = _map_columns([_clean_text(c) for c in r])
        if len(m) > best_score and ("total_amount" in m or "member_name" in m):
            best_score, header_idx, col_map = len(m), idx, m

    if header_idx < 0 or best_score < 3:
        raise ValueError("Could not detect Collection Report columns in this file.")

    report = ParsedReport(source_path=str(path), source_format=fmt)

    # Extract EDC / dates / branch from metadata rows
    for r in rows[:header_idx]:
        cleaned = [_clean_text(c) for c in r if _clean_text(c)]
        for i, cell in enumerate(cleaned):
            low = cell.lower().rstrip(" :")
            if low == "edc" and i + 1 < len(cleaned):
                report.edc = cleaned[i + 1]
            elif low == "from date" and i + 1 < len(cleaned):
                report.from_date = cleaned[i + 1]
            elif low == "to date" and i + 1 < len(cleaned):
                report.to_date = cleaned[i + 1]
    if report.edc and "-" in report.edc:
        b = report.edc.split("-", 1)[1].strip()
        if b:
            report.branch_name = b

    def _get(r: list[object], key: str) -> object:
        idx = col_map.get(key)
        return "" if (idx is None or idx >= len(r)) else r[idx]

    records: list[CollectionRecord] = []
    for r in rows[header_idx + 1 :]:
        if len([_clean_text(c) for c in r if _clean_text(c)]) < 3:
            continue
        member = _clean_text(_get(r, "member_name"))
        rec_date = _clean_text(_get(r, "recovery_date"))
        amt = _parse_amount(_get(r, "total_amount"))
        if member.lower() in {"total", "grand total"} or rec_date.lower() in {"total", "grand total"}:
            continue
        co = _clean_text(_get(r, "co_name")) or "ALL"
        ledger = _clean_text(_get(r, "ledger_name")) or _clean_text(_get(r, "transaction_mode")) or "CASH"
        if not member and not amt:
            continue
        records.append(
            CollectionRecord(
                recovery_date=rec_date,
                co_name=co,
                total_amount=amt,
                receipt_number=_clean_id(_get(r, "receipt_number")),
                ledger_name=ledger,
                transaction_mode=_clean_text(_get(r, "transaction_mode")),
                member_name=member,
            )
        )

    if not records:
        raise ValueError("No collection data rows were found.")
    report.records = records
    if not report.from_date and records[0].recovery_date:
        report.from_date = records[0].recovery_date
    return report


def report_date_tag(report: ParsedReport) -> str:
    raw = report.from_date or (report.records[0].recovery_date if report.records else "")
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw.strip(), fmt).strftime("%Y%m%d")
        except ValueError:
            continue
    return datetime.now().strftime("%Y%m%d")


# ---------------------------------------------------------------------------
# Narration builders (Row 2 & Row 4 exact format)
# ---------------------------------------------------------------------------

def _fmt_num(val: float) -> str:
    if abs(val - round(val)) > 1e-6:
        return f"{val:.2f}"
    return str(int(round(val)))


def build_bank_deposit_text(
    report: ParsedReport,
    bank_label: str = "",
    yesterday_cash: float = 0.0,
    yesterday_receipts: str = "",
) -> str:
    bank = (bank_label or f"MGB {report.branch_name}").strip()
    total_cash = round(report.cash_total + max(0.0, yesterday_cash), 2)
    words = amount_to_words_upper(total_cash)
    rcpts = ",".join(report.cash_receipts)
    y_rcpt = _clean_text(yesterday_receipts)
    if y_rcpt:
        rcpts = f"{rcpts},{y_rcpt}" if rcpts else y_rcpt
    return f"TODAYS BANK DEPOSIT IN {bank} ---{_fmt_num(total_cash)}/- {words} RE NO--{rcpts}"


def build_phonepe_text(report: ParsedReport) -> str:
    total_phone = report.phonepe_total
    words = amount_to_words_upper(total_phone)
    rcpts = ",".join(report.phonepe_receipts)
    return f"TODAYS PHONE PAY COLLECTION ---{_fmt_num(total_phone)}/- {words} RE NO--{rcpts}"


# ---------------------------------------------------------------------------
# Excel exporter matching exact reference colors, merges & formulas
# ---------------------------------------------------------------------------

@dataclass
class DepositOptions:
    output_dir: str
    bank_label: str = ""
    yesterday_cash: float = 0.0
    yesterday_receipts: str = ""
    # Mapping: column key (CO name / custom staff key / "Yesterday") -> {denom: note_count}
    denominations: dict[str, dict[int, int]] = field(default_factory=dict)
    # Optional custom staff column plan: list of (display_label, key_name, expected_cash)
    staff_columns: Optional[list[tuple[str, str, float]]] = None
    filename: Optional[str] = None


_THIN = Side(border_style="thin", color="000000")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

_FILL_GREEN = PatternFill("solid", fgColor="92D050")
_FILL_BLUE = PatternFill("solid", fgColor="00B0F0")
_FILL_YELLOW = PatternFill("solid", fgColor="FFFF00")
_FILL_RED = PatternFill("solid", fgColor="FF0000")
_FILL_PURPLE = PatternFill("solid", fgColor="7030A0")
_FILL_INFO = PatternFill("solid", fgColor="F2F2F2")


def _inject_cached_values(xlsx_path: Path, cached: dict[str, float | int]) -> None:
    if not cached:
        return
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns_main)
    ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

    tmp_fd, tmp_name = tempfile.mkstemp(suffix=".xlsx", dir=str(xlsx_path.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "xl/worksheets/sheet1.xml":
                    root = ET.fromstring(data)
                    for c_elem in root.iter(f"{{{ns_main}}}c"):
                        ref = c_elem.attrib.get("r")
                        if ref in cached and c_elem.find(f"{{{ns_main}}}f") is not None:
                            if c_elem.attrib.get("t") in ("str", "s", "inlineStr"):
                                del c_elem.attrib["t"]
                            v_elem = c_elem.find(f"{{{ns_main}}}v")
                            if v_elem is None:
                                v_elem = ET.SubElement(c_elem, f"{{{ns_main}}}v")
                            v_elem.text = str(cached[ref])
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)
        os.replace(tmp_path, xlsx_path)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def generate_deposit_excel(report: ParsedReport, options: DepositOptions) -> dict[str, object]:
    """Generate the exact Daily Deposit & Denomination Excel workbook matching the reference format."""
    out_dir = Path(options.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    deposit_text = build_bank_deposit_text(
        report, options.bank_label, options.yesterday_cash, options.yesterday_receipts
    )
    phonepe_text = build_phonepe_text(report)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.views.sheetView[0].showGridLines = True

    # Dynamic blocks: custom staff columns from Settings (if supplied), else raw COs + Yesterday + TOTAL
    if options.staff_columns is not None:
        co_blocks = list(options.staff_columns)
    else:
        co_blocks = [(short_co_label(co), co, report.co_cash_total(co)) for co in report.co_names]
    all_blocks: list[tuple[str, str, float, PatternFill]] = []
    for idx, (label, full_name, expected) in enumerate(co_blocks):
        # Last staff block uses yellow highlight, earlier blocks use blue — mirrors reference
        fill = _FILL_YELLOW if idx == len(co_blocks) - 1 else _FILL_BLUE
        all_blocks.append((label, full_name, expected, fill))
    all_blocks.append(("Yesterday", "Yesterday", round(max(0.0, options.yesterday_cash), 2), _FILL_YELLOW))

    total_block_start_col = 2 + len(all_blocks) * 4  # 1-indexed (B=2, +4 per block incl 1 spacer)
    end_banner_col = max(14, total_block_start_col + 2)  # at least N (14) like reference C2:N2

    # Spacer column A
    ws.column_dimensions["A"].width = 3.0

    # ---- Row 2: Bank Deposit Narration Banner (green #92D050, C2:<end>2) ----
    ws.merge_cells(start_row=2, start_column=3, end_row=2, end_column=end_banner_col)
    c2 = ws.cell(2, 3, deposit_text)
    c2.font = Font(name="Arial", size=10, bold=True, color="000000")
    c2.fill = _FILL_GREEN
    c2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 42.0

    # ---- Row 4: Phone Pay Narration Banner (green #92D050, C4:<end>4) ----
    ws.merge_cells(start_row=4, start_column=3, end_row=4, end_column=end_banner_col)
    c4 = ws.cell(4, 3, phonepe_text)
    c4.font = Font(name="Arial", size=10, bold=True, color="000000")
    c4.fill = _FILL_GREEN
    c4.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 38.0

    # ---- Row 6: Quick Summary Strip (merged cleanly across columns so zero text clips) ----
    dep_tot = round(report.cash_total + max(0.0, options.yesterday_cash), 2)
    summary_items = [
        (2, 2, "Date:", 3, 4, report.from_date or ""),
        (6, 7, "Today Cash:", 8, 8, int(round(report.cash_total)) if report.cash_total.is_integer() else report.cash_total),
        (10, 11, "Yesterday:", 12, 12, int(round(options.yesterday_cash)) if float(options.yesterday_cash).is_integer() else options.yesterday_cash),
        (14, 15, "Deposit Total:", 16, 16, int(round(dep_tot)) if dep_tot.is_integer() else dep_tot),
        (18, 19, "Phone Pay:", 20, 20, int(round(report.phonepe_total)) if report.phonepe_total.is_integer() else report.phonepe_total),
    ]
    ws.row_dimensions[6].height = 18.0
    for l1, l2, lbl, v1, v2, val in summary_items:
        if l2 > l1:
            ws.merge_cells(start_row=6, start_column=l1, end_row=6, end_column=l2)
        if v2 > v1:
            ws.merge_cells(start_row=6, start_column=v1, end_row=6, end_column=v2)
        cl = ws.cell(6, l1, lbl)
        cl.font = Font(name="Aptos Narrow", size=10.5, bold=True)
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cv = ws.cell(6, v1, val)
        cv.font = Font(name="Aptos Narrow", size=10.5, bold=True)
        cv.alignment = Alignment(horizontal="left", vertical="center")

    # ---- Denomination Blocks (Rows 9–19) ----
    cached: dict[str, float | int] = {}
    count_col_letters: list[str] = []

    for b_idx, (label, key_name, expected_cash, hdr_fill) in enumerate(all_blocks):
        col_denom = 2 + b_idx * 4
        col_count = col_denom + 1
        col_total = col_denom + 2
        col_spacer = col_denom + 3

        d_let = get_column_letter(col_denom)
        c_let = get_column_letter(col_count)
        t_let = get_column_letter(col_total)
        count_col_letters.append(c_let)

        ws.column_dimensions[d_let].width = 7.5
        ws.column_dimensions[c_let].width = 8.0
        ws.column_dimensions[t_let].width = 11.0
        ws.column_dimensions[get_column_letter(col_spacer)].width = 3.5

        # Row 9 merged header
        ws.merge_cells(start_row=9, start_column=col_denom, end_row=9, end_column=col_total)
        for cc in range(col_denom, col_total + 1):
            hc = ws.cell(9, cc)
            hc.fill = hdr_fill
            hc.border = _BORDER
        hdr = ws.cell(9, col_denom, label)
        hdr.font = Font(name="Aptos Narrow", size=11, bold=True, color="000000")
        hdr.alignment = Alignment(horizontal="center", vertical="center")

        counts_map = options.denominations.get(key_name, {}) or options.denominations.get(label, {})
        running_sum = 0
        for r_off, denom in enumerate(DENOMINATIONS):
            row = 10 + r_off
            cnt_val = counts_map.get(denom, None)
            prod_val = (denom * cnt_val) if isinstance(cnt_val, (int, float)) else 0
            running_sum += prod_val

            cd = ws.cell(row, col_denom, denom)
            cd.font = Font(name="Aptos Narrow", size=11)
            cd.alignment = Alignment(horizontal="right", vertical="center")
            cd.border = _BORDER

            cc = ws.cell(row, col_count, cnt_val if (cnt_val not in (None, 0)) else None)
            cc.font = Font(name="Aptos Narrow", size=11)
            cc.alignment = Alignment(horizontal="center", vertical="center")
            cc.border = _BORDER

            ct = ws.cell(row, col_total, f"={d_let}{row}*{c_let}{row}")
            ct.font = Font(name="Aptos Narrow", size=11)
            ct.alignment = Alignment(horizontal="right", vertical="center")
            ct.border = _BORDER
            cached[f"{t_let}{row}"] = int(round(prod_val))

        # Row 19 TOTAL
        c_blank = ws.cell(19, col_denom, None)
        c_blank.border = _BORDER

        c_tot_lbl = ws.cell(19, col_count, "TOTAL")
        c_tot_lbl.font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
        c_tot_lbl.fill = _FILL_RED
        c_tot_lbl.alignment = Alignment(horizontal="center", vertical="center")
        c_tot_lbl.border = _BORDER

        c_tot_val = ws.cell(19, col_total, f"=SUM({t_let}10:{t_let}18)")
        c_tot_val.font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
        c_tot_val.fill = _FILL_PURPLE
        c_tot_val.alignment = Alignment(horizontal="right", vertical="center")
        c_tot_val.border = _BORDER
        cached[f"{t_let}19"] = int(round(running_sum))

        # Helpful Row 20–21: Expected Cash (from Raw Data) & Difference
        ws.cell(20, col_denom, "Exp.").font = Font(name="Aptos Narrow", size=9.5, bold=True)
        ws.cell(20, col_denom).fill = _FILL_INFO
        ws.cell(20, col_denom).border = _BORDER
        ws.cell(20, col_count, "Cash").font = Font(name="Aptos Narrow", size=9.5, bold=True)
        ws.cell(20, col_count).fill = _FILL_INFO
        ws.cell(20, col_count).alignment = Alignment(horizontal="center")
        ws.cell(20, col_count).border = _BORDER
        exp_num = int(round(expected_cash)) if float(expected_cash).is_integer() else expected_cash
        ce = ws.cell(20, col_total, exp_num)
        ce.font = Font(name="Aptos Narrow", size=9.5, bold=True)
        ce.fill = _FILL_INFO
        ce.alignment = Alignment(horizontal="right")
        ce.border = _BORDER

        ws.cell(21, col_denom, "Diff.").font = Font(name="Aptos Narrow", size=9.5, bold=True)
        ws.cell(21, col_denom).border = _BORDER
        ws.cell(21, col_count, "(+/-)").font = Font(name="Aptos Narrow", size=9.5)
        ws.cell(21, col_count).alignment = Alignment(horizontal="center")
        ws.cell(21, col_count).border = _BORDER
        cdiff = ws.cell(21, col_total, f"={t_let}19-{t_let}20")
        cdiff.font = Font(name="Aptos Narrow", size=9.5, bold=True)
        cdiff.alignment = Alignment(horizontal="right")
        cdiff.border = _BORDER
        cached[f"{t_let}21"] = int(round(running_sum - expected_cash))

    # ---- TOTAL Block (red header #FF0000) ----
    td_col = total_block_start_col
    tc_col = td_col + 1
    tt_col = td_col + 2
    td_let, tc_let, tt_let = get_column_letter(td_col), get_column_letter(tc_col), get_column_letter(tt_col)

    ws.column_dimensions[td_let].width = 7.5
    ws.column_dimensions[tc_let].width = 8.5
    ws.column_dimensions[tt_let].width = 12.0

    ws.merge_cells(start_row=9, start_column=td_col, end_row=9, end_column=tt_col)
    for cc in range(td_col, tt_col + 1):
        hc = ws.cell(9, cc)
        hc.fill = _FILL_RED
        hc.border = _BORDER
    th = ws.cell(9, td_col, "TOTAL")
    th.font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
    th.alignment = Alignment(horizontal="center", vertical="center")

    grand_count_sum = 0
    grand_amt_sum = 0
    for r_off, denom in enumerate(DENOMINATIONS):
        row = 10 + r_off
        row_cnt = sum(
            (options.denominations.get(k, {}) or options.denominations.get(lbl, {})).get(denom, 0) or 0
            for lbl, k, _exp, _fl in all_blocks
        )
        row_amt = denom * row_cnt
        grand_count_sum += row_cnt
        grand_amt_sum += row_amt

        c_d = ws.cell(row, td_col, denom)
        c_d.font = Font(name="Aptos Narrow", size=11)
        c_d.alignment = Alignment(horizontal="right", vertical="center")
        c_d.border = _BORDER

        sum_cnt_expr = "+".join(f"{let}{row}" for let in count_col_letters)
        c_c = ws.cell(row, tc_col, f"={sum_cnt_expr}")
        c_c.font = Font(name="Aptos Narrow", size=11)
        c_c.alignment = Alignment(horizontal="center", vertical="center")
        c_c.border = _BORDER
        cached[f"{tc_let}{row}"] = int(round(row_cnt))

        c_a = ws.cell(row, tt_col, f"={td_let}{row}*{tc_let}{row}")
        c_a.font = Font(name="Aptos Narrow", size=11)
        c_a.alignment = Alignment(horizontal="right", vertical="center")
        c_a.border = _BORDER
        cached[f"{tt_let}{row}"] = int(round(row_amt))

    ws.cell(19, td_col, None).border = _BORDER
    c_gt_lbl = ws.cell(19, tc_col, "TOTAL")
    c_gt_lbl.font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
    c_gt_lbl.fill = _FILL_RED
    c_gt_lbl.alignment = Alignment(horizontal="center", vertical="center")
    c_gt_lbl.border = _BORDER

    c_gt_val = ws.cell(19, tt_col, f"=SUM({tt_let}10:{tt_let}18)")
    c_gt_val.font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
    c_gt_val.fill = _FILL_PURPLE
    c_gt_val.alignment = Alignment(horizontal="right", vertical="center")
    c_gt_val.border = _BORDER
    cached[f"{tt_let}19"] = int(round(grand_amt_sum))

    # Row 20–21 Grand Expected Deposit & Diff
    ws.cell(20, td_col, "Exp.").font = Font(name="Aptos Narrow", size=9.5, bold=True)
    ws.cell(20, td_col).fill = _FILL_INFO
    ws.cell(20, td_col).border = _BORDER
    ws.cell(20, tc_col, "Deposit").font = Font(name="Aptos Narrow", size=9.5, bold=True)
    ws.cell(20, tc_col).fill = _FILL_INFO
    ws.cell(20, tc_col).alignment = Alignment(horizontal="center")
    ws.cell(20, tc_col).border = _BORDER
    c_gexp = ws.cell(20, tt_col, int(round(dep_tot)) if dep_tot.is_integer() else dep_tot)
    c_gexp.font = Font(name="Aptos Narrow", size=9.5, bold=True)
    c_gexp.fill = _FILL_INFO
    c_gexp.alignment = Alignment(horizontal="right")
    c_gexp.border = _BORDER

    ws.cell(21, td_col, "Diff.").font = Font(name="Aptos Narrow", size=9.5, bold=True)
    ws.cell(21, td_col).border = _BORDER
    ws.cell(21, tc_col, "(+/-)").font = Font(name="Aptos Narrow", size=9.5)
    ws.cell(21, tc_col).alignment = Alignment(horizontal="center")
    ws.cell(21, tc_col).border = _BORDER
    c_gdiff = ws.cell(21, tt_col, f"={tt_let}19-{tt_let}20")
    c_gdiff.font = Font(name="Aptos Narrow", size=9.5, bold=True)
    c_gdiff.alignment = Alignment(horizontal="right")
    c_gdiff.border = _BORDER
    cached[f"{tt_let}21"] = int(round(grand_amt_sum - dep_tot))

    # Row heights for clean visual polish
    ws.row_dimensions[9].height = 22.0
    for r in range(10, 19):
        ws.row_dimensions[r].height = 18.0
    ws.row_dimensions[19].height = 20.0
    ws.row_dimensions[20].height = 17.0
    ws.row_dimensions[21].height = 17.0

    # A4 Landscape Fit-to-1-Page Print Setup (clean, large, readable!)
    ws.page_setup.paperSize = Worksheet.PAPERSIZE_A4
    ws.page_setup.orientation = Worksheet.ORIENTATION_LANDSCAPE
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.scale = None
    ws.page_margins = PageMargins(left=0.25, right=0.25, top=0.4, bottom=0.4, header=0.2, footer=0.2)
    ws.print_options.horizontalCentered = True
    ws.print_area = f"B1:{tt_let}21"

    wb.calculation.fullCalcOnLoad = True

    fname = options.filename or f"{report_date_tag(report)}_DailyDepositSheet.xlsx"
    if not fname.lower().endswith(".xlsx"):
        fname += ".xlsx"
    out_path = out_dir / fname
    if out_path.exists():
        try:
            with open(out_path, "ab"):
                pass
        except PermissionError:
            out_path = out_path.with_name(f"{out_path.stem}_{datetime.now().strftime('%H%M%S')}.xlsx")

    wb.save(out_path)
    wb.close()
    _inject_cached_values(out_path, cached)

    return {
        "path": str(out_path),
        "deposit_text": deposit_text,
        "phonepe_text": phonepe_text,
        "cash_total": report.cash_total,
        "yesterday_cash": options.yesterday_cash,
        "grand_deposit": dep_tot,
        "phonepe_total": report.phonepe_total,
        "cash_receipts": report.cash_receipts,
        "phonepe_receipts": report.phonepe_receipts,
    }
