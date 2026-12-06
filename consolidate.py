"""
Branch workbook consolidator
----------------------------
Takes a .zip (or a single .xlsx) containing branch sheets, identifies each sheet by the
short code in ID_CELL, renames it using branches.csv, keeps the branch order of the CSV,
and adds a SUMMARY sheet (pulling VALUE_CELL / VALUE_LABEL from every branch sheet),
plus WITHDRAWN FOR ORGANIZATION ACCOUNT, MPESA TILL CHARGES, and TOTAL WITHDRAWN
(all shown as positive numbers).
When statements span more than one day, also adds per-date sheets (DD.MM.YYYY) after SUMMARY
with the same horizontal layout.

Command line:
    python consolidate.py upload.zip                       (uses branches.csv beside this file)
    python consolidate.py upload.zip --branches my.csv --id-cell B2 --value-cell H6
"""
import argparse, csv, io, os, re, sys, zipfile
from copy import copy
from collections import Counter, defaultdict
from datetime import date, datetime, time

try:
    import xlrd  # only needed for old .xls files
except ImportError:  # pragma: no cover
    xlrd = None

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- settings
ID_CELL = "B2"            # cell holding the branch short code on every branch sheet
VALUE_CELL = "H6"         # cell pulled into the SUMMARY sheet
VALUE_LABEL = "Total Paid In:"  # if set, the value is the cell to the RIGHT of this label (rows 1-10); VALUE_CELL is the fallback
SUMMARY_NAME = "SUMMARY"  # placed right after branch sheets (before any multi-day date sheets)
SKIP_SHEETS = {"summary"} # sheets in the upload that are ignored (case-insensitive)
HOLDER_CELL = "B1"        # account-holder name (used to name unmapped sheets); only used if A1 says "Account Holder"
CODE_PATTERN = re.compile(r"^(?=.*\d)[A-Z0-9][A-Z0-9_-]{0,19}$")  # what an ID looks like: J037, WH01N, 1270226
DEFAULT_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), "branches.csv")
FONT = "Arial"

# Force specific short codes / account holders to map to a target branch sheet name
BRANCH_ALIASES = {
    "6677970": "Mesora",
    "JAZA-BURUBURU": "Mesora",
}

# Statement table & multi-day sheet settings
TX_START_ROW = 8          # Row 7 is column headers; data rows start on Row 8
TS_COL_B = 2              # Column B (1-based): Completion Time
TS_COL_C = 3              # Column C (1-based): Initiation Time
DETAILS_COL = 4           # Column D (1-based): Transaction description / Details
PAID_IN_COL = 6           # Column F (1-based): Paid In
WITHDRAWN_COL = 7         # Column G (1-based): Withdrawn
ORG_SETTLEMENT_DESC = "merchant account to organization settlement account"
DAILY_SHEET_FMT = "%d.%m.%Y"  # e.g. 01.12.2026
# -------------------------------------------------------------------------


def _hkey(text):
    """Account-holder text -> comparable key (ignores case, spaces, dashes, punctuation)."""
    return re.sub(r"[^a-z0-9]+", "", str(text or "").lower())


def _desc_key(text):
    """Normalized description text for matching Column D."""
    return re.sub(r"\s+", " ", str(text or "").strip().lower())


def load_branches(csv_source):
    """
    Returns ordered list of (code, sheet_name, till, holder, inactive).
    """
    if isinstance(csv_source, bytes):
        text = csv_source.decode("utf-8-sig")
    elif os.path.exists(str(csv_source)):
        with open(csv_source, encoding="utf-8-sig", newline="") as f:
            text = f.read()
    else:
        text = str(csv_source)
    rows, seen = [], set()
    for i, r in enumerate(csv.reader(io.StringIO(text))):
        r = [x.strip() for x in r] + [""] * 5
        if i == 0 and r[0].lower().replace(" ", "") in ("shortcode", "code"):
            continue
        code, name, till, holder = r[0].upper(), r[1], r[2].upper(), r[3]
        inactive = r[4].lower().startswith("inactive")
        keys = {k for k in (code, till) if k}
        if not keys or keys & seen:
            continue
        seen |= keys
        rows.append((code, name, till, holder, inactive))
    return rows


def _norm(v):
    if v is None or isinstance(v, (datetime,)):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().upper()


def _safe_title(name, used):
    name = re.sub(r"[\[\]:*?/\\]", "-", str(name)).strip().strip("'") or "Sheet"
    name = name[:31]
    base, n = name, 2
    while name.lower() in used:
        suffix = f" ({n})"
        name = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(name.lower())
    return name


def _xls_sheets(data):
    """Reads an old .xls file with xlrd and returns list of openpyxl worksheets."""
    if xlrd is None:
        raise RuntimeError("the 'xlrd' package is needed to read .xls files (pip install xlrd)")
    book = xlrd.open_workbook(file_contents=data, formatting_info=True)
    wb = Workbook()
    out, style_cache = [], {}
    for i, sh in enumerate(book.sheets()):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = sh.name[:31] or f"Sheet{i + 1}"
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                t, v = sh.cell_type(r, c), sh.cell_value(r, c)
                if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK) or (t == xlrd.XL_CELL_TEXT and v == ""):
                    continue
                if t == xlrd.XL_CELL_DATE:
                    v = xlrd.xldate_as_datetime(v, book.datemode)
                elif t == xlrd.XL_CELL_BOOLEAN:
                    v = bool(v)
                elif t == xlrd.XL_CELL_ERROR:
                    v = xlrd.error_text_from_code.get(v, "#ERROR")
                cell = ws.cell(row=r + 1, column=c + 1, value=v)
                xi = sh.cell_xf_index(r, c)
                if xi not in style_cache:
                    xf = book.xf_list[xi]
                    f = book.font_list[xf.font_index]
                    fmt = book.format_map[xf.format_key].format_str
                    style_cache[xi] = (Font(name=f.name, size=(f.height or 200) / 20,
                                            bold=bool(f.bold), italic=bool(f.italic)), fmt)
                font, fmt = style_cache[xi]
                cell.font = copy(font)
                if fmt and fmt != "General":
                    cell.number_format = fmt
        for col, ci in sh.colinfo_map.items():
            d = ws.column_dimensions[get_column_letter(col + 1)]
            d.width = ci.width / 256
            d.hidden = bool(ci.hidden)
        for rlo, rhi, clo, chi in sh.merged_cells:
            ws.merge_cells(start_row=rlo + 1, end_row=rhi, start_column=clo + 1, end_column=chi)
        out.append(ws)
    return out


_NUM = re.compile(r"^-?(0|[1-9]\d{0,14})(\.\d+)?$")


def _csv_sheet(data, name):
    """Reads a .csv statement into an openpyxl worksheet. Numeric text below the header block becomes numbers."""
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    wb = Workbook()
    ws = wb.active
    ws.title = (os.path.splitext(name)[0] or "Sheet")[:31]
    for r, row in enumerate(csv.reader(io.StringIO(text, newline=""))):
        for c, v in enumerate(row):
            v = v.strip()
            if v == "":
                continue
            cell = ws.cell(row=r + 1, column=c + 1)
            if r >= 7 and _NUM.match(v):
                cell.value = float(v) if "." in v else int(v)
                cell.number_format = "#,##0.00"
            else:
                cell.value = v
    for col, w in zip("ABCDEFGHIJKLMN", (18, 24, 20, 40, 18, 14, 14, 14, 12, 30, 34, 20, 10, 10)):
        ws.column_dimensions[col].width = w
    return [ws]


def _collect_sheets(upload_name, upload_bytes, report):
    """Returns list of dicts: {src_file, src_sheet, ws, age, pos, n_in_file} for every sheet in the upload."""
    EXT = (".xlsx", ".xlsm", ".xls", ".csv")
    files = []
    if upload_name.lower().endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(upload_bytes)) as z:
            for info in z.infolist():
                n = info.filename
                base = os.path.basename(n)
                if (info.is_dir() or "__MACOSX" in n or base.startswith("~$")
                        or not base.lower().endswith(EXT)):
                    continue
                files.append((n, z.read(info), datetime(*info.date_time).timestamp()))
    else:
        files.append((upload_name, upload_bytes, 0))
    out, pos = [], 0
    for fname, data, age in files:
        try:
            if fname.lower().endswith(".csv"):
                wss = _csv_sheet(data, os.path.basename(fname))
            elif fname.lower().endswith(".xls"):
                wss = _xls_sheets(data)
            else:
                wss = load_workbook(io.BytesIO(data)).worksheets
        except Exception as e:
            report["unreadable"].append(f"{os.path.basename(fname)}: {e}")
            continue
        for ws in wss:
            out.append(dict(src_file=os.path.basename(fname), src_sheet=ws.title, ws=ws,
                            age=age, pos=pos, n_in_file=len(wss)))
            pos += 1
    return out


def _copy_sheet(src, dst, style_cache):
    for row in src.iter_rows():
        for c in row:
            if c.value is None and not c.has_style:
                continue
            d = dst.cell(row=c.row, column=c.column, value=c.value)
            if c.has_style:
                key = tuple(c._style)
                if key in style_cache:
                    d._style = copy(style_cache[key])
                else:
                    d.font, d.fill, d.border = copy(c.font), copy(c.fill), copy(c.border)
                    d.alignment, d.protection = copy(c.alignment), copy(c.protection)
                    d.number_format = c.number_format
                    style_cache[key] = copy(d._style)
            if c.comment:
                d.comment = Comment(c.comment.text, c.comment.author or "")
            if c.hyperlink and c.hyperlink.target:
                d.hyperlink = c.hyperlink.target
    for key, dim in src.column
