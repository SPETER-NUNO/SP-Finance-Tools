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
    for key, dim in src.column_dimensions.items():
        nd = dst.column_dimensions[key]
        nd.width, nd.hidden = dim.width, dim.hidden
        nd.min, nd.max = dim.min, dim.max
    for idx, dim in src.row_dimensions.items():
        if dim.height is not None:
            dst.row_dimensions[idx].height = dim.height
        if dim.hidden:
            dst.row_dimensions[idx].hidden = True
    for rng in src.merged_cells.ranges:
        dst.merge_cells(str(rng))
    dst.freeze_panes = src.freeze_panes
    if src.auto_filter and src.auto_filter.ref:
        dst.auto_filter.ref = src.auto_filter.ref
    if src.sheet_properties.tabColor is not None:
        dst.sheet_properties.tabColor = copy(src.sheet_properties.tabColor)


def _holder(ws):
    """Account-holder name from the export header (A1 = 'Account Holder:', B1 = name)."""
    try:
        if str(ws["A1"].value or "").lower().startswith("account holder"):
            return str(ws[HOLDER_CELL].value or "").strip()
    except Exception:
        pass
    return ""


def _same_content(a, b):
    """Compare the transaction table only (row 8 down), ignoring header details like report time."""
    ra = [tuple(r) for r in a.iter_rows(min_row=TX_START_ROW, values_only=True)]
    rb = [tuple(r) for r in b.iter_rows(min_row=TX_START_ROW, values_only=True)]
    return ra == rb


def _find_value_cell(ws, label, fallback):
    """Returns (cell coordinate, found_by_label)."""
    if label:
        want = label.strip().lower().rstrip(":")
        for row in ws.iter_rows(min_row=1, max_row=10):
            for c in row:
                if isinstance(c.value, str) and c.value.strip().lower().rstrip(":") == want:
                    return ws.cell(row=c.row, column=c.column + 1).coordinate, True
    return fallback, False


_DATE_FORMATS = (
    "%d-%m-%Y %H:%M:%S", "%d-%m-%Y %H:%M", "%d-%m-%y %H:%M:%S", "%d-%m-%y %H:%M", "%d-%m-%Y", "%d-%m-%y",
    "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%y %H:%M:%S", "%d/%m/%y %H:%M", "%d/%m/%Y", "%d/%m/%y",
    "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M", "%Y/%m/%d",
)


def _to_datetime(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime.combine(v, time.min)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 20000 <= v <= 80000:
            try:
                from openpyxl.utils.datetime import from_excel
                dt = from_excel(v)
                if isinstance(dt, datetime):
                    return dt
                if isinstance(dt, date):
                    return datetime.combine(dt, time.min)
            except Exception:
                pass
    if isinstance(v, str):
        s = v.strip()
        for f in _DATE_FORMATS:
            try:
                return datetime.strptime(s, f)
            except ValueError:
                pass
    return None


def _to_date(v):
    dt = _to_datetime(v)
    return dt.date() if dt else None


def _to_amount(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        cleaned = v.strip().replace(",", "").replace("KES", "").replace("KSH", "").strip()
        if cleaned.startswith("(") and cleaned.endswith(")"):
            cleaned = "-" + cleaned[1:-1].strip()
        if not cleaned:
            return None
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def _extract_statement_metrics(ws):
    """
    Scans transaction rows (from TX_START_ROW downward) and returns positive figures:
      - daily_paid_in: dict[date, float] summing Column F (Paid In) per calendar date
      - org_withdrawn: positive float sum of withdrawn amounts (Column G) where Column D
        contains 'Merchant Account to Organization Settlement Account'
      - till_charges: positive float sum of all other withdrawn amounts (Column G)
      - daily_org_withdrawn: dict[date, float] (positive)
      - daily_till_charges: dict[date, float] (positive)
    """
    daily_paid_in = defaultdict(float)
    daily_org_withdrawn = defaultdict(float)
    daily_till_charges = defaultdict(float)
    org_withdrawn = 0.0
    till_charges = 0.0

    for r in range(TX_START_ROW, ws.max_row + 1):
        val_b = ws.cell(row=r, column=TS_COL_B).value
        val_c = ws.cell(row=r, column=TS_COL_C).value
        desc = _desc_key(ws.cell(row=r, column=DETAILS_COL).value)
        paid_amt = _to_amount(ws.cell(row=r, column=PAID_IN_COL).value)
        w_amt = _to_amount(ws.cell(row=r, column=WITHDRAWN_COL).value)

        tx_date = _to_date(val_b) or _to_date(val_c)

        if paid_amt is not None and paid_amt != 0.0 and tx_date is not None:
            daily_paid_in[tx_date] += paid_amt

        if w_amt is not None and w_amt != 0.0:
            mag = abs(w_amt)
            if desc == ORG_SETTLEMENT_DESC or ORG_SETTLEMENT_DESC in desc:
                org_withdrawn += mag
                if tx_date is not None:
                    daily_org_withdrawn[tx_date] += mag
            else:
                till_charges += mag
                if tx_date is not None:
                    daily_till_charges[tx_date] += mag

    return dict(
        daily_paid_in=dict(daily_paid_in),
        org_withdrawn=round(org_withdrawn, 2),
        till_charges=round(till_charges, 2),
        daily_org_withdrawn=dict(daily_org_withdrawn),
        daily_till_charges=dict(daily_till_charges),
    )


def _period(ws):
    """(from_date, to_date) read from the 'Time Period: From <date> To <date>' header row, else None."""
    for row in ws.iter_rows(min_row=1, max_row=10):
        if str(row[0].value or "").strip().lower().startswith("time period"):
            vals = [c.value for c in row]
            lows = [str(v).strip().lower() if isinstance(v, str) else "" for v in vals]
            try:
                d1 = _to_date(vals[lows.index("from") + 1])
                d2 = _to_date(vals[lows.index("to") + 1])
            except (ValueError, IndexError):
                return None
            return (d1, d2) if d1 and d2 else None
    return None


def _fmt_period(p):
    if not p:
        return "not found"
    f = lambda d: d.strftime("%d %b %Y")
    return f(p[0]) if p[0] == p[1] else f"{f(p[0])} to {f(p[1])}"


def consolidate(upload_name, upload_bytes, branches, id_cell=ID_CELL, value_cell=VALUE_CELL, value_label=VALUE_LABEL):
    """
    Returns (xlsx_bytes, updated_branches_csv_text, report_dict).
    branches: ordered list from load_branches().
    """
    report = dict(total_sheets=0, new_branches=[], unidentified=[], duplicates=[], missing=[],
                  skipped=[], empty_value=[], unreadable=[], renamed=[], label_missing=[],
                  period_text="", period_mismatch=[], period_unknown=[],
                  matched_by_holder=[], inactive=[], inactive_with_statement=[],
                  daily_dates=[])
    keymap, holdermap, namemap = {}, {}, {}
    for i, (code, name, till, holder, inactive) in enumerate(branches):
        for k in (code, till):
            if k:
                keymap[k] = i
        if holder and _hkey(holder) not in holdermap:
            holdermap[_hkey(holder)] = i
        if name and name.strip().lower() not in namemap:
            namemap[name.strip().lower()] = i

    alias_lookup = {str(k).strip().upper(): str(v).strip() for k, v in BRANCH_ALIASES.items()}

    sheets = []
    for s in _collect_sheets(upload_name, upload_bytes, report):
        if s["src_sheet"].strip().lower() in SKIP_SHEETS:
            report["skipped"].append(f'{s["src_file"]} > {s["src_sheet"]}')
        else:
            sheets.append(s)
    for s in sheets:
        s["period"] = _period(s["ws"])
    counts = Counter(s["period"] for s in sheets if s["period"])
    major = counts.most_common(1)[0][0] if counts else None

    identified, new, unidentified = {}, [], []
    fill_till, fill_holder = {}, {}

    for s in sheets:
        raw = s["ws"][id_cell].value
        ident = _norm(raw)
        s["id"], s["holder"] = ident, _holder(s["ws"])
        label = f'{s["src_file"]}' + (f' > {s["src_sheet"]}' if s["n_in_file"] > 1 else "")
        s["label"] = label
        valid = bool(CODE_PATTERN.match(ident))

        alias_target = alias_lookup.get(ident) or alias_lookup.get(s["holder"].strip().upper())
        idx, by_holder, by_alias = None, False, False
        if alias_target:
            idx = namemap.get(alias_target.lower())
            if idx is not None:
                by_alias = True
            else:
                s["alias_name"] = alias_target

        if idx is None and valid:
            idx = keymap.get(ident)
        if idx is None and s["holder"] and _hkey(s["holder"]) in holdermap:
            idx, by_holder = holdermap[_hkey(s["holder"])], True
        if idx is None and not valid and not alias_target:
            s["why"] = (f"cell {id_cell} is empty" if not ident
                        else f"cell {id_cell} holds '{raw}', which is not a valid ID")
            unidentified.append(s)
            continue
        first = identified.get(idx) if idx is not None else next(
            (n for n in new if n["id"] == ident or (n.get("alias_name") and n.get("alias_name").lower() == (s.get("alias_name") or "").lower())),
            None,
        )
        if first is not None:
            keep, drop = first, s
            if major and s["period"] == major and first["period"] != major:
                keep, drop = s, first
                if idx is not None:
                    identified[idx] = s
                else:
                    new[new.index(first)] = s
            if _same_content(keep["ws"], drop["ws"]):
                why = "identical transactions"
            else:
                why = (f'DIFFERENT transactions - kept period {_fmt_period(keep["period"])} ({keep["ws"].max_row} rows), '
                       f'ignored period {_fmt_period(drop["period"])} ({drop["ws"].max_row} rows); check which one you want')
            report["duplicates"].append(f'{ident or s["holder"]}: {drop["label"]} ignored - same branch as {keep["label"]} ({why})')
        elif idx is not None:
            identified[idx] = s
            if by_alias:
                report["renamed"].append(
                    f'{branches[idx][1]}: aliased from "{ident or s["holder"]}" to "{alias_target}"')
                if valid and not branches[idx][2]:
                    fill_till[idx] = ident
                if s["holder"] and not branches[idx][3]:
                    fill_holder[idx] = s["holder"]
            elif by_holder and valid:
                report["matched_by_holder"].append(
                    f'{branches[idx][1]}: matched by account holder "{s["holder"]}" - till number {ident} added to branches_updated.csv')
                fill_till[idx] = ident
            if not branches[idx][3] and s["holder"]:
                fill_holder[idx] = s["holder"]
            if not branches[idx][2] and valid and idx not in fill_till:
                fill_till[idx] = ident
        else:
            new.append(s)

    new.sort(key=lambda s: (s["age"], s["pos"]))
    unidentified.sort(key=lambda s: (s["age"], s["pos"]))

    plan = []
    for i, (code, name, till, holder, inactive) in enumerate(branches):
        title = name or holder or code or till
        if i in identified:
            s = identified[i]
            note = "Marked INACTIVE in branches.csv but a statement was uploaded" if inactive else ""
            if inactive:
                report["inactive_with_statement"].append(title)
            plan.append((code, s["id"], title, s, note, i))
        elif inactive:
            plan.append((code, till, title, None, "INACTIVE - blank sheet, no statement expected", i))
            report["inactive"].append(title)
        else:
            exp = f' (expected account holder: {holder})' if holder else ""
            report["missing"].append(f"{code or till} - {title}{exp}")
    for s in new:
        shown_new = s.get("alias_name") or s["holder"] or s["id"]
        plan.append(("", s["id"], shown_new, s, "NEW - not in branches.csv", None))
        report["new_branches"].append(f'{s["id"]} - {shown_new}  [{s["label"]}]')
    for s in unidentified:
        title = s["src_sheet"] if s["n_in_file"] > 1 else os.path.splitext(s["src_file"])[0]
        plan.append(("", "", title, s, "UNIDENTIFIED - " + s["why"], None))
        report["unidentified"].append(f'{s["label"]}: {s["why"]}')

    included = [p for p in plan if p[3] is not None]
    if major:
        n_ok = sum(1 for p in included if p[3]["period"] == major)
        report["period_text"] = f"{_fmt_period(major)}  ({n_ok} of {len(included)} statements)"
    else:
        report["period_text"] = "could not be read from the statements"

    out = Workbook()
    out.remove(out.active)
    used = {SUMMARY_NAME.lower()}
    summary_rows = []
    for code, ident, title, s, note, idx in plan:
        shown = title
        title = _safe_title(title, used)
        ws = out.create_sheet(title)
        vcell = None
        metrics = dict(daily_paid_in={}, org_withdrawn=None, till_charges=None,
                       daily_org_withdrawn={}, daily_till_charges={})
        if s is None:
            ws.sheet_properties.tabColor = "BFBFBF"
        else:
            _copy_sheet(s["ws"], ws, s.setdefault("_cache", {}))
            vcell, by_label = _find_value_cell(s["ws"], value_label, value_cell)
            if value_label and not by_label:
                report["label_missing"].append(f'{title}: label "{value_label}" not found, used {vcell}')
            if s["ws"][vcell].value in (None, ""):
                report["empty_value"].append(f"{title}: {vcell} is empty")
            if s["period"] is None:
                report["period_unknown"].append(f'{title}: no "Time Period" found in the statement  [{s["label"]}]')
            else:
                per = _fmt_period(s["period"])
                if major and s["period"] != major:
                    report["period_mismatch"].append(f'{title}: {per}  (others: {_fmt_period(major)})  [{s["label"]}]')
                    note = (note + "; " if note else "") + "PERIOD DIFFERS from the other statements"
            metrics = _extract_statement_metrics(s["ws"])

        summary_rows.append(dict(
            idx=idx,
            name=shown,
            sheet=title,
            vcell=vcell,
            has_statement=(s is not None),
            period=s["period"] if s else None,
            per_ok=(not s) or (not major) or s["period"] == major,
            note=note,
            daily_paid_in=metrics["daily_paid_in"],
            org_withdrawn=metrics["org_withdrawn"],
            till_charges=metrics["till_charges"],
            daily_org_withdrawn=metrics["daily_org_withdrawn"],
            daily_till_charges=metrics["daily_till_charges"],
        ))
    report["total_sheets"] = len(plan)

    # ------------------------------------------------------------ SUMMARY
    by_idx = {r["idx"]: r for r in summary_rows if r["idx"] is not None}
    cols = []
    for i, (code, name, till, holder, inactive) in enumerate(branches):
        r = by_idx.get(i)
        if r:
            cols.append(r)
        else:
            cols.append(dict(
                idx=i, name=name or holder or code or till, sheet=None, vcell=None,
                has_statement=False, period=None, per_ok=True, note="No statement yet",
                daily_paid_in={}, org_withdrawn=None, till_charges=None,
                daily_org_withdrawn={}, daily_till_charges={}
            ))
    cols += [r for r in summary_rows if r["idx"] is None]

    sm = out.create_sheet(SUMMARY_NAME)
    FN = "Aptos Narrow"
    grey = PatternFill("solid", start_color="F2F2F2")
    dark = PatternFill("solid", start_color="A6A6A6")
    totfill = PatternFill("solid", start_color="D9D9D9")
    thin = Side(style="thin")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    NUM = "#,##0.00;\\(#,##0.00\\);\\-"
    first, lastc = 2, 1 + len(cols)
    tc = lastc + 1
    L = get_column_letter

    def put(ws_target, row, col, value=None, fill=None, border=None, color="000000", nf=None, bold=False, size=11, align=None):
        c = ws_target.cell(row=row, column=col, value=value)
        c.font = Font(name=FN, size=size, color=color, bold=bold)
        if fill:
            c.fill = fill
        if border:
            c.border = border
        if nf:
            c.number_format = nf
        if align:
            c.alignment = align
        return c

    def short_note(note):
        out_parts = []
        for part in [p.strip() for p in note.split(";") if p.strip()]:
            if part.startswith(("No statement", "INACTIVE")):
                out_parts.append("Statement not included")
            elif part.startswith("NEW"):
                out_parts.append("New")
            elif part.startswith("PERIOD DIFFERS"):
                out_parts.append("Period differs")
            elif part.startswith("UNIDENTIFIED"):
                out_parts.append("Unidentified")
            elif part.startswith("Marked INACTIVE"):
                out_parts.append("Marked inactive - statement uploaded")
            else:
                out_parts.append(part)
        return "; ".join(out_parts)

    mid = Alignment(horizontal="center", vertical="center", wrap_text=True)
    put(sm, 1, 1, f"Statement period: {report['period_text']}", dark, bold=True,
        align=Alignment(horizontal="left", vertical="center"))
    for col in range(2, tc + 1):
        sm.cell(row=1, column=col).fill = dark
    sm.merge_cells(start_row=1, start_column=1, end_row=1, end_column=tc)
    sm.row_dimensions[1].height = 28.5

    put(sm, 2, 1, "STATEMENT PERIOD", bold=True, size=10)
    put(sm, 3, 1, "BRANCH", grey, box, align=mid)
    put(sm, 4, 1, "MPESA STATEMENT(Total Paid in)", None, box)
    put(sm, 5, 1, "Note", None, box)
    put(sm, 6, 1, "WITHDRAWN FOR ORGANIZATION ACCOUNT", None, box)
    put(sm, 7, 1, "MPESA TILL CHARGES", None, box)
    put(sm, 8, 1, "TOTAL WITHDRAWN", None, box)
    sm.row_dimensions[3].height = 36.5

    for n, r in enumerate(cols):
        col = first + n
        clet = L(col)
        p = r["period"]
        if p:
            txt = f"{p[0]:%d/%m}" if p[0] == p[1] else f"{p[0]:%d/%m}-{p[1]:%d/%m}"
            if p[0].year != p[1].year:
                txt = f"{p[0]:%d/%m/%y}-{p[1]:%d/%m/%y}"
        else:
            txt = None
        put(sm, 2, col, txt, color="595959" if r["per_ok"] else "FF0000", bold=not r["per_ok"], size=9,
            align=Alignment(horizontal="center"))
        h = put(sm, 3, col, r["name"], grey, box, align=mid)
        if r["sheet"]:
            q = r["sheet"].replace("'", "''")
            h.hyperlink = f"#'{q}'!A1"
            if r["vcell"]:
                put(sm, 4, col, f"='{q}'!{r['vcell']}", nf=NUM)
        put(sm, 5, col, short_note(r["note"]) or None, color="C00000")
        if r["has_statement"]:
            put(sm, 6, col, abs(float(r["org_withdrawn"] or 0.0)), nf=NUM)
            put(sm, 7, col, abs(float(r["till_charges"] or 0.0)), nf=NUM)
            put(sm, 8, col, f"={clet}6+{clet}7", nf=NUM)
        else:
            put(sm, 6, col, None, nf=NUM)
            put(sm, 7, col, None, nf=NUM)
            put(sm, 8, col, None, nf=NUM)

    put(sm, 3, tc, "TOTALS", grey, box, align=mid)
    put(sm, 4, tc, f"=SUM({L(first)}4:{L(lastc)}4)", totfill, box, nf=NUM)
    put(sm, 6, tc, f"=SUM({L(first)}6:{L(lastc)}6)", totfill, box, nf=NUM)
    put(sm, 7, tc, f"=SUM({L(first)}7:{L(lastc)}7)", totfill, box, nf=NUM)
    put(sm, 8, tc, f"=SUM({L(first)}8:{L(lastc)}8)", totfill, box, nf=NUM)

    sm.column_dimensions["A"].width = 38
    for n, r in enumerate(cols):
        sm.column_dimensions[L(first + n)].width = max(14, min(len(str(r["name"])) + 3, 26))
    sm.column_dimensions[L(tc)].width = 16

    # ------------------------------------------------- MULTI-DAY PAID-IN SHEETS (HORIZONTAL, LIKE SUMMARY)
    all_tx_dates = sorted({
        d
        for r in cols
        for d in r.get("daily_paid_in", {}).keys()
    })
    if len(all_tx_dates) > 1:
        for d in all_tx_dates:
            day_label = d.strftime(DAILY_SHEET_FMT)
            day_title = _safe_title(day_label, used)
            report["daily_dates"].append(day_title)
            dws = out.create_sheet(day_title)

            put(dws, 1, 1, f"Statement date: {d.strftime('%d %b %Y')}", dark, bold=True,
                align=Alignment(horizontal="left", vertical="center"))
            for col in range(2, tc + 1):
                dws.cell(row=1, column=col).fill = dark
            dws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=tc)
            dws.row_dimensions[1].height = 28.5

            put(dws, 2, 1, "STATEMENT DATE", bold=True, size=10)
            put(dws, 3, 1, "BRANCH", grey, box, align=mid)
            put(dws, 4, 1, "MPESA STATEMENT(Total Paid in)", None, box)
            put(dws, 5, 1, "Note", None, box)
            put(dws, 6, 1, "WITHDRAWN FOR ORGANIZATION ACCOUNT", None, box)
            put(dws, 7, 1, "MPESA TILL CHARGES", None, box)
            put(dws, 8, 1, "TOTAL WITHDRAWN", None, box)
            dws.row_dimensions[3].height = 36.5

            for n, r in enumerate(cols):
                col = first + n
                clet = L(col)
                amt = round(float(r.get("daily_paid_in", {}).get(d, 0.0)), 2)
                d_org = round(abs(float(r.get("daily_org_withdrawn", {}).get(d, 0.0))), 2)
                d_chg = round(abs(float(r.get("daily_till_charges", {}).get(d, 0.0))), 2)

                put(dws, 2, col, d.strftime("%d/%m"), color="595959", size=9,
                    align=Alignment(horizontal="center"))
                h = put(dws, 3, col, r["name"], grey, box, align=mid)
                if r["sheet"]:
                    q = r["sheet"].replace("'", "''")
                    h.hyperlink = f"#'{q}'!A1"
                put(dws, 4, col, amt, nf=NUM)
                put(dws, 5, col, short_note(r["note"]) or None, color="C00000")
                if r["has_statement"]:
                    put(dws, 6, col, d_org, nf=NUM)
                    put(dws, 7, col, d_chg, nf=NUM)
                    put(dws, 8, col, f"={clet}6+{clet}7", nf=NUM)
                else:
                    put(dws, 6, col, None, nf=NUM)
                    put(dws, 7, col, None, nf=NUM)
                    put(dws, 8, col, None, nf=NUM)

            put(dws, 3, tc, "TOTALS", grey, box, align=mid)
            put(dws, 4, tc, f"=SUM({L(first)}4:{L(lastc)}4)", totfill, box, nf=NUM)
            put(dws, 6, tc, f"=SUM({L(first)}6:{L(lastc)}6)", totfill, box, nf=NUM)
            put(dws, 7, tc, f"=SUM({L(first)}7:{L(lastc)}7)", totfill, box, nf=NUM)
            put(dws, 8, tc, f"=SUM({L(first)}8:{L(lastc)}8)", totfill, box, nf=NUM)

            dws.column_dimensions["A"].width = 38
            for n, r in enumerate(cols):
                dws.column_dimensions[L(first + n)].width = max(14, min(len(str(r["name"])) + 3, 26))
            dws.column_dimensions[L(tc)].width = 16

    out.calculation.fullCalcOnLoad = True

    buf = io.BytesIO()
    out.save(buf)

    # updated CSV: existing rows (blanks filled in where learned) + any new IDs appended (oldest -> newest)
    sio = io.StringIO()
    w = csv.writer(sio, lineterminator="\n")
    w.writerow(["Short code", "Sheet name", f"Till number ({id_cell})", "Account holder", "Status (blank = active, Inactive)"])
    for i, (code, name, till, holder, inactive) in enumerate(branches):
        w.writerow([code, name, till or fill_till.get(i, ""), holder or fill_holder.get(i, ""), "Inactive" if inactive else ""])
    for s in new:
        w.writerow(["", s.get("alias_name") or s["holder"] or s["id"], s["id"], s["holder"], ""])
    return buf.getvalue(), sio.getvalue(), report


def format_report(rep, id_cell=ID_CELL, value_cell=VALUE_CELL):
    L = [f"STATEMENT PERIOD: {rep['period_text']}", ""]
    L += [f"Consolidated {rep['total_sheets']} branch sheet(s) + {SUMMARY_NAME}.", ""]
    if rep.get("daily_dates"):
        L += [f"Daily Paid-In sheets generated ({len(rep['daily_dates'])}): {', '.join(rep['daily_dates'])}", ""]

    def block(title, items):
        if items:
            L.append(f"{title} ({len(items)})")
            L.extend("  - " + i for i in items)
            L.append("")

    block("STATEMENTS WITH A DIFFERENT PERIOD - check these", rep["period_mismatch"])
    block("STATEMENTS WITH NO READABLE PERIOD", rep["period_unknown"])
    block("NEW BRANCHES DETECTED - not in branches.csv. Placed after the known branches, oldest to newest. "
          "Fill in their Short code / Sheet name in branches_updated.csv", rep["new_branches"])
    block("MATCHED BY ACCOUNT HOLDER (till number was not in branches.csv)", rep["matched_by_holder"])
    block("ALIASED BRANCHES", rep["renamed"])
    block(f"UNIDENTIFIED SHEETS (no valid ID in {id_cell}; placed after new branches)", rep["unidentified"])
    block("UNREADABLE FILES (not included)", rep["unreadable"])
    block("DUPLICATES (ignored)", rep["duplicates"])
    block("INACTIVE BRANCHES WITH A STATEMENT UPLOADED - update their Status in branches.csv", rep["inactive_with_statement"])
    block("VALUE LABEL NOT FOUND (fell back to the fixed cell)", rep["label_missing"])
    block("SHEETS WHERE THE SUMMARY VALUE CELL IS EMPTY (SUMMARY shows blank)", rep["empty_value"])
    block("STATEMENT NOT YET UPLOADED (branch is in branches.csv)", rep["missing"])
    block("INACTIVE BRANCHES (blank sheet kept)", rep["inactive"])
    block("IGNORED SHEETS", rep["skipped"])
    if not (rep["period_mismatch"] or rep["new_branches"] or rep["unidentified"] or rep["duplicates"]
            or rep["unreadable"] or rep["label_missing"] or rep["period_unknown"]):
        L.append("No new, unrecognised or mismatched statements.")
    return "\n".join(L).rstrip() + "\n"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("upload", help=".zip of workbooks (.xlsx/.xls), or a single workbook")
    ap.add_argument("--branches", default=DEFAULT_CSV)
    ap.add_argument("--id-cell", default=ID_CELL)
    ap.add_argument("--value-cell", default=VALUE_CELL, help="fixed cell, used when the label is blank or not found")
    ap.add_argument("--value-label", default=VALUE_LABEL, help='label to look for, e.g. "Total Paid In:" (blank = always use --value-cell)')
    ap.add_argument("--out-dir", default=".")
    a = ap.parse_args()
    with open(a.upload, "rb") as f:
        data = f.read()
    xlsx, new_csv, rep = consolidate(os.path.basename(a.upload), data, load_branches(a.branches),
                                     a.id_cell.upper(), a.value_cell.upper(), a.value_label)
    stem = os.path.splitext(os.path.basename(a.upload))[0]
    os.makedirs(a.out_dir, exist_ok=True)
    p = os.path.join(a.out_dir, f"Consolidated_{stem}.xlsx")
    open(p, "wb").write(xlsx)
    open(os.path.join(a.out_dir, "branches_updated.csv"), "w", encoding="utf-8").write(new_csv)
    text = format_report(rep, a.id_cell.upper(), a.value_cell.upper())
    open(os.path.join(a.out_dir, f"Consolidation_report_{stem}.txt"), "w", encoding="utf-8").write(text)
    print(text)
    print("Saved:", p)


if __name__ == "__main__":
    main()
