"""
Branch workbook consolidator
----------------------------
Takes a .zip (or a single .xlsx) containing branch sheets, identifies each sheet by the
short code in ID_CELL, renames it using branches.csv, keeps the branch order of the CSV,
and adds a SUMMARY sheet (always last) pulling VALUE_CELL from every branch sheet.

Command line:
    python consolidate.py upload.zip                       (uses branches.csv beside this file)
    python consolidate.py upload.zip --branches my.csv --id-cell B2 --value-cell H6
"""
import argparse, csv, io, os, re, sys, zipfile
from copy import copy
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- settings
ID_CELL = "B2"            # cell holding the branch short code on every branch sheet
VALUE_CELL = "H6"         # cell pulled into the SUMMARY sheet
SUMMARY_NAME = "SUMMARY"  # always the last sheet
SKIP_SHEETS = {"summary"} # sheets in the upload that are ignored (case-insensitive)
CODE_PATTERN = re.compile(r"^[A-Z]{1,4}\d{1,4}[A-Z]?$")  # what a short code looks like, e.g. J037, WH01N
DEFAULT_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), "branches.csv")
FONT = "Arial"
# -------------------------------------------------------------------------


def load_branches(csv_source):
    """Returns ordered list of (code, sheet_name). Accepts a path or text/bytes."""
    if isinstance(csv_source, bytes):
        text = csv_source.decode("utf-8-sig")
    elif os.path.exists(str(csv_source)):
        with open(csv_source, encoding="utf-8-sig", newline="") as f:
            text = f.read()
    else:
        text = str(csv_source)
    rows, seen = [], set()
    for r in csv.reader(io.StringIO(text)):
        if len(r) < 2:
            continue
        code, name = r[0].strip().upper(), r[1].strip()
        if not code or code in ("SHORT CODE", "SHORTCODE", "CODE"):
            continue
        if code in seen:
            continue
        seen.add(code)
        rows.append((code, name or code))
    return rows


def _norm(v):
    return "" if v is None else str(v).strip().upper()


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


def _collect_sheets(upload_name, upload_bytes):
    """Yields dicts: {src_file, src_sheet, ws, age} for every sheet in the upload."""
    files = []  # (display name, bytes, age)
    if upload_name.lower().endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(upload_bytes)) as z:
            for info in z.infolist():
                n = info.filename
                base = os.path.basename(n)
                if (info.is_dir() or "__MACOSX" in n or base.startswith("~$")
                        or not base.lower().endswith((".xlsx", ".xlsm"))):
                    continue
                age = datetime(*info.date_time).timestamp()
                files.append((n, z.read(info), age))
    else:
        files.append((upload_name, upload_bytes, 0))
    out, pos = [], 0
    for fname, data, age in files:
        wb = load_workbook(io.BytesIO(data))
        for ws in wb.worksheets:
            out.append(dict(src_file=fname, src_sheet=ws.title, ws=ws, age=age, pos=pos))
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


def consolidate(upload_name, upload_bytes, branches, id_cell=ID_CELL, value_cell=VALUE_CELL):
    """
    Returns (xlsx_bytes, updated_branches_csv_text, report_dict).
    branches: ordered list of (code, sheet_name).
    """
    known = {code: name for code, name in branches}
    sheets = _collect_sheets(upload_name, upload_bytes)

    report = dict(total_sheets=0, new_branches=[], unidentified=[], duplicates=[],
                  missing=[], skipped=[], empty_value=[], renamed=[])
    identified, new, unidentified = {}, [], []

    for s in sheets:
        if s["src_sheet"].strip().lower() in SKIP_SHEETS:
            report["skipped"].append(f'{s["src_file"]} › {s["src_sheet"]}')
            continue
        raw = s["ws"][id_cell].value
        code = _norm(raw)
        s["code"] = code
        if not CODE_PATTERN.match(code):
            s["why"] = ("cell " + id_cell + " is empty") if not code else \
                       f"cell {id_cell} holds '{raw}', which is not a short code"
            unidentified.append(s)
        elif code in known:
            if code in identified:
                report["duplicates"].append(
                    f'{code}: "{s["src_sheet"]}" ({s["src_file"]}) ignored - already used by '
                    f'"{identified[code]["src_sheet"]}" ({identified[code]["src_file"]})')
            else:
                identified[code] = s
        else:
            if any(n["code"] == code for n in new):
                report["duplicates"].append(f'{code}: duplicate new-branch sheet "{s["src_sheet"]}" ignored')
            else:
                new.append(s)

    # oldest -> newest (file date in the zip, then position in the upload)
    new.sort(key=lambda s: (s["age"], s["pos"]))
    unidentified.sort(key=lambda s: (s["age"], s["pos"]))

    plan = []  # (code, sheet title wanted, source, status)
    for code, name in branches:
        if code in identified:
            plan.append((code, name, identified[code], ""))
        else:
            report["missing"].append(f"{code} - {name}")
    for s in new:
        plan.append((s["code"], s["code"], s, "NEW - not in branches.csv"))
        report["new_branches"].append(
            f'{s["code"]} (sheet "{s["src_sheet"]}" in {s["src_file"]}) - add it to branches.csv with its proper name')
    for s in unidentified:
        plan.append(("?", s["src_sheet"], s, "UNIDENTIFIED - " + s["why"]))
        report["unidentified"].append(f'"{s["src_sheet"]}" in {s["src_file"]}: {s["why"]}')

    out = Workbook()
    out.remove(out.active)
    used = {SUMMARY_NAME.lower()}
    summary_rows = []
    for code, title, s, status in plan:
        title = _safe_title(title, used)
        ws = out.create_sheet(title)
        _copy_sheet(s["ws"], ws, s.setdefault("_cache", {}))
        if s["src_sheet"] != title:
            report["renamed"].append(f'{s["src_sheet"]} -> {title}')
        if s["ws"][value_cell].value in (None, ""):
            report["empty_value"].append(f"{title}: {value_cell} is empty")
        summary_rows.append((code, title, status))
    report["total_sheets"] = len(plan)

    # ------------------------------------------------------------ SUMMARY (last)
    sm = out.create_sheet(SUMMARY_NAME)
    head_fill = PatternFill("solid", start_color="1F3864")
    thin = Side(style="thin", color="BFBFBF")
    headers = ["Short code", "Branch (sheet)", f"Value ({value_cell})", "Note"]
    for i, h in enumerate(headers, 1):
        c = sm.cell(row=1, column=i, value=h)
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
    for r, (code, title, status) in enumerate(summary_rows, 2):
        q = title.replace("'", "''")
        sm.cell(row=r, column=1, value=code)
        link = sm.cell(row=r, column=2, value=title)
        link.hyperlink = f"#'{q}'!A1"
        link.font = Font(name=FONT, color="0563C1", underline="single")
        v = sm.cell(row=r, column=3, value=f"=IF('{q}'!{value_cell}=\"\",\"\",'{q}'!{value_cell})")
        v.number_format = "#,##0.00;(#,##0.00);-"
        sm.cell(row=r, column=4, value=status)
        for col in (1, 3, 4):
            sm.cell(row=r, column=col).font = Font(name=FONT, color="C00000" if (col == 4 and status) else "000000")
        for col in range(1, 5):
            sm.cell(row=r, column=col).border = Border(bottom=thin)
        if status:
            for col in range(1, 5):
                sm.cell(row=r, column=col).fill = PatternFill("solid", start_color="FFF2CC")
    last = len(summary_rows) + 1
    t = last + 1
    sm.cell(row=t, column=2, value="TOTAL").font = Font(name=FONT, bold=True)
    tot = sm.cell(row=t, column=3, value=f"=SUM(C2:C{last})" if summary_rows else 0)
    tot.font = Font(name=FONT, bold=True)
    tot.number_format = "#,##0.00;(#,##0.00);-"
    for col in range(1, 5):
        sm.cell(row=t, column=col).border = Border(top=Side(style="medium"))
    for col, w in zip("ABCD", (12, 30, 18, 60)):
        sm.column_dimensions[col].width = w
    sm.freeze_panes = "A2"
    out.calculation.fullCalcOnLoad = True

    buf = io.BytesIO()
    out.save(buf)

    # updated CSV: existing rows + any new codes appended in order
    sio = io.StringIO()
    w = csv.writer(sio, lineterminator="\n")
    w.writerow(["Short code", "Sheet name"])
    for code, name in branches:
        w.writerow([code, name])
    for s in new:
        w.writerow([s["code"], s["code"]])
    return buf.getvalue(), sio.getvalue(), report


def format_report(rep, id_cell=ID_CELL, value_cell=VALUE_CELL):
    L = [f"Consolidated {rep['total_sheets']} branch sheet(s) + {SUMMARY_NAME}.", ""]

    def block(title, items):
        if items:
            L.append(f"{title} ({len(items)})")
            L.extend("  - " + i for i in items)
            L.append("")

    block("NEW BRANCHES DETECTED (not in branches.csv, placed after known branches, oldest to newest)", rep["new_branches"])
    block(f"UNIDENTIFIED SHEETS (no valid short code in {id_cell}; placed after new branches)", rep["unidentified"])
    block("BRANCHES IN branches.csv WITH NO SHEET IN THIS UPLOAD", rep["missing"])
    block("DUPLICATE CODES (ignored)", rep["duplicates"])
    block(f"SHEETS WHERE {value_cell} IS EMPTY (SUMMARY shows blank)", rep["empty_value"])
    block("IGNORED SHEETS", rep["skipped"])
    if not (rep["new_branches"] or rep["unidentified"] or rep["duplicates"]):
        L.append("No new or unrecognised sheets - everything matched branches.csv.")
    return "\n".join(L).rstrip() + "\n"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("upload", help=".zip of workbooks, or a single .xlsx")
    ap.add_argument("--branches", default=DEFAULT_CSV)
    ap.add_argument("--id-cell", default=ID_CELL)
    ap.add_argument("--value-cell", default=VALUE_CELL)
    ap.add_argument("--out-dir", default=".")
    a = ap.parse_args()
    with open(a.upload, "rb") as f:
        data = f.read()
    xlsx, new_csv, rep = consolidate(os.path.basename(a.upload), data, load_branches(a.branches),
                                     a.id_cell.upper(), a.value_cell.upper())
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
