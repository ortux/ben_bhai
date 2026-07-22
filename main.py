"""
Lithology Summary Report Generator
-----------------------------------
Reads a raw drilling/lithology log (input.xlsx) and produces a clean,
formatted "Lithology Summary Report" workbook, grouped by borehole + seam.

Each borehole (BH ID) gets its own status (asked separately in the UI,
detected automatically from the input file) and its own self-contained
section in the report — sections are stacked one after another in the
order the boreholes were detected.

This version:
  * Detects all unique BH IDs in the input file and asks for a status
    per borehole (instead of one status for the whole report).
  * Fixes the grouping bug (rows were grouped by SEAM only, which silently
    merged data from different boreholes that happen to share a seam name).
  * Fixes the broken auto-filter range from the original script.
  * Adds real error handling (missing file, missing columns, bad/blank
    numeric cells, empty input) instead of crashing with a raw traceback.
  * Replaces the console input() prompts with a proper desktop GUI
    (file pickers, per-borehole status fields, live log, progress bar).
  * Redesigns the output workbook: nicer header/branding, one styled
    section per borehole (its own table, subtotal and info block),
    conditional colour-scale on Recovery %, auto-sized columns, an
    overall summary chart, and a generation timestamp.

Run with:  python lithology_summary_gui.py
Requires:  pip install openpyxl
"""

import os
import re
import queue
import threading
import traceback
from collections import defaultdict
from datetime import datetime

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

REQUIRED_COLUMNS = ["BH ID", "RF", "TO", "LTH", "LREC", "LTYP", "SEAM"]

HEADER_DARK = "1F4E78"
HEADER_BLUE = "4F81BD"
SECTION_TEAL = "2E7D6E"
TOTAL_RED = "C0504D"
TOTAL_YELLOW = "FFF2CC"
INFO_DARK = "1F4E78"
INFO_GREEN = "D9EAD3"
WHITE = "FFFFFF"

N_COLS = 11  # A..K


class ReportError(Exception):
    """Raised for expected, user-facing problems (bad file, missing columns...)."""


def safe_float(value, row_no, col_name, warnings):
    """Convert a cell value to float, logging a warning instead of crashing."""
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        warnings.append(
            f"Row {row_no}: '{col_name}' value {value!r} is not numeric — treated as 0."
        )
        return 0.0


def _map_headers(ws):
    headers = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v:
            headers[str(v).strip()] = c
    missing = [r for r in REQUIRED_COLUMNS if r not in headers]
    if missing:
        raise ReportError(
            "The input file is missing required column(s): "
            + ", ".join(missing)
            + "\n\nExpected header row to contain: "
            + ", ".join(REQUIRED_COLUMNS)
        )
    return headers


def detect_bh_ids(input_path):
    """Scan the input file and return the list of unique BH IDs, in first-seen order.
    Used by the GUI to build one status field per borehole before generation."""
    if not os.path.isfile(input_path):
        raise ReportError(f"Input file not found:\n{input_path}")
    try:
        wb = load_workbook(input_path, data_only=True, read_only=True)
    except Exception as e:
        raise ReportError(f"Could not open the input file. Is it a valid .xlsx?\n\n{e}")

    ws = wb.active
    headers = _map_headers(ws)

    bh_ids = []
    seen = set()
    for row in ws.iter_rows(min_row=2, values_only=False):
        seam = row[headers["SEAM"] - 1].value
        if seam in (None, ""):
            continue
        bh = row[headers["BH ID"] - 1].value
        bh = str(bh).strip() if bh not in (None, "") else "UNKNOWN"
        if bh not in seen:
            seen.add(bh)
            bh_ids.append(bh)

    wb.close()
    if not bh_ids:
        raise ReportError(
            "No rows with a SEAM value were found — nothing to summarise."
        )
    return bh_ids


def _sanitize_table_name(name, used_names):
    base = re.sub(r"[^A-Za-z0-9_]", "_", name)
    if not base or base[0].isdigit():
        base = "T_" + base
    candidate = "Tbl_" + base
    i = 2
    while candidate in used_names:
        candidate = f"Tbl_{base}_{i}"
        i += 1
    used_names.add(candidate)
    return candidate


# --------------------------------------------------------------------------
# Core report generation (no UI code in here — kept testable / reusable)
# --------------------------------------------------------------------------
def generate_report(input_path, output_path, month, rig_no, statuses, log=print):
    """
    statuses: dict mapping BH ID -> status string. Any BH ID found in the
    data that is missing from this dict falls back to "N/A" (with a warning).
    """
    warnings = []

    if not os.path.isfile(input_path):
        raise ReportError(f"Input file not found:\n{input_path}")

    log("Opening input workbook...")
    try:
        wb = load_workbook(input_path, data_only=True)
    except Exception as e:
        raise ReportError(f"Could not open the input file. Is it a valid .xlsx?\n\n{e}")

    ws = wb.active
    if ws.max_row < 2:
        raise ReportError("The input sheet has no data rows.")

    headers = _map_headers(ws)

    log("Reading and grouping rows by Borehole + Seam...")

    # Group by (BH ID, SEAM) — NOT by SEAM alone, so two different
    # boreholes that happen to hit the same seam name are never merged.
    groups = defaultdict(
        lambda: {
            "BH ID": "",
            "SEAM": "",
            "RF": [],
            "TO": [],
            "LTH": 0.0,
            "LREC": 0.0,
            "LTYP": set(),
        }
    )

    bh_order = []  # unique BH IDs, first-seen order
    bh_last_to = {}  # BH ID -> max TO seen for that borehole
    data_rows_found = 0

    for i in range(2, ws.max_row + 1):
        seam = ws.cell(i, headers["SEAM"]).value
        if seam in (None, ""):
            continue

        bh = ws.cell(i, headers["BH ID"]).value
        bh = str(bh).strip() if bh not in (None, "") else "UNKNOWN"

        rf = safe_float(ws.cell(i, headers["RF"]).value, i, "RF", warnings)
        to = safe_float(ws.cell(i, headers["TO"]).value, i, "TO", warnings)
        lth = safe_float(ws.cell(i, headers["LTH"]).value, i, "LTH", warnings)
        lrec = safe_float(ws.cell(i, headers["LREC"]).value, i, "LREC", warnings)
        ltyp = ws.cell(i, headers["LTYP"]).value

        key = (bh, str(seam).strip())
        g = groups[key]
        g["BH ID"] = bh
        g["SEAM"] = str(seam).strip()
        g["RF"].append(rf)
        g["TO"].append(to)
        g["LTH"] += lth
        g["LREC"] += lrec
        if ltyp:
            g["LTYP"].add(str(ltyp).strip())

        if bh not in bh_order:
            bh_order.append(bh)
        bh_last_to[bh] = max(bh_last_to.get(bh, 0.0), to)
        data_rows_found += 1

    if data_rows_found == 0:
        raise ReportError(
            "No rows with a SEAM value were found — nothing to summarise."
        )

    for bh in bh_order:
        if bh not in statuses or not str(statuses[bh]).strip():
            warnings.append(f"No status supplied for BH ID '{bh}' — used 'N/A'.")

    # --- build output workbook -------------------------------------------
    log("Building formatted report...")
    out = Workbook()
    sh = out.active
    sh.title = "Lithology Summary"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Title band
    sh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=N_COLS)
    title_cell = sh.cell(1, 1)
    title_cell.value = "LITHOLOGY SUMMARY REPORT"
    title_cell.font = Font(size=18, bold=True, color=WHITE, name="Calibri")
    title_cell.fill = PatternFill("solid", fgColor=HEADER_DARK)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    sh.row_dimensions[1].height = 30

    # Borehole details — one line, right under the heading: BID, status and
    # depth for every borehole, so the full picture is visible at a glance.
    detail_parts = [
        f"{bh}: {str(statuses.get(bh, 'N/A')).strip() or 'N/A'} — Depth {bh_last_to.get(bh, 0.0):.2f} m"
        for bh in bh_order
    ]
    sh.merge_cells(start_row=2, start_column=1, end_row=2, end_column=N_COLS)
    detail_cell = sh.cell(2, 1)
    detail_cell.value = "BOREHOLE DETAILS:   " + "    |    ".join(detail_parts)
    detail_cell.font = Font(size=10, bold=True, color=INFO_DARK, name="Calibri")
    detail_cell.fill = PatternFill("solid", fgColor=INFO_GREEN)
    detail_cell.alignment = Alignment(horizontal="center", vertical="center")
    sh.row_dimensions[2].height = 18

    sh.merge_cells(start_row=3, start_column=1, end_row=3, end_column=N_COLS)
    sub_cell = sh.cell(3, 1)
    sub_cell.value = (
        f"Month: {month}   |   Rig No.: {rig_no}   |   Boreholes: {len(bh_order)}   |   "
        f"Generated: {datetime.now().strftime('%d-%b-%Y %H:%M')}"
    )
    sub_cell.font = Font(size=10, italic=True, color=WHITE, name="Calibri")
    sub_cell.fill = PatternFill("solid", fgColor=HEADER_BLUE)
    sub_cell.alignment = Alignment(horizontal="center", vertical="center")
    sh.row_dimensions[3].height = 18

    col_heads = [
        "MONTH",
        "RIG NO.",
        "BH ID",
        "RF",
        "TO",
        "LTH",
        "REC.%",
        "LREC",
        "LTYP",
        "SEAM",
        "REMARKS",
    ]

    used_table_names = set()
    grand_total_lth = 0.0
    grand_total_lrec = 0.0
    bh_summary_rows = []  # (bh, overall_rec_pct) for the summary chart

    row = 5
    for bh in bh_order:
        status = str(statuses.get(bh, "N/A")).strip() or "N/A"

        # --- section header bar -------------------------------------------------
        sh.merge_cells(start_row=row, start_column=1, end_row=row, end_column=N_COLS)
        sec = sh.cell(row, 1)
        sec.value = f"BOREHOLE : {bh}      STATUS : {status}"
        sec.font = Font(bold=True, size=12, color=WHITE, name="Calibri")
        sec.fill = PatternFill("solid", fgColor=SECTION_TEAL)
        sec.alignment = Alignment(horizontal="left", indent=1, vertical="center")
        sh.row_dimensions[row].height = 22
        row += 1

        # --- column header row ----------------------------------------------------
        header_row = row
        for col, h in enumerate(col_heads, 1):
            cell = sh.cell(header_row, col)
            cell.value = h
            cell.font = Font(bold=True, color=WHITE, name="Calibri")
            cell.fill = PatternFill("solid", fgColor=HEADER_BLUE)
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
            cell.border = border
        sh.row_dimensions[header_row].height = 20
        row += 1
        first_data_row = row

        bh_groups = {k: v for k, v in groups.items() if k[0] == bh}

        def sort_key(item):
            (_, seam), data = item
            return min(data["RF"]) if data["RF"] else 0

        bh_total_lth = 0.0
        bh_total_lrec = 0.0

        for (_, seam), data in sorted(bh_groups.items(), key=sort_key):
            rf = min(data["RF"])
            to = max(data["TO"])
            lth = round(data["LTH"], 2)
            lrec = round(data["LREC"], 2)
            bh_total_lth += lth
            bh_total_lrec += lrec
            rec = round((lrec / lth) * 100, 2) if lth else 0.0

            vals = [
                month,
                rig_no,
                data["BH ID"],
                round(rf, 2),
                round(to, 2),
                lth,
                rec,
                lrec,
                ", ".join(sorted(data["LTYP"])),
                seam,
                "",
            ]

            for col, val in enumerate(vals, 1):
                cell = sh.cell(row, col)
                cell.value = val
                cell.border = border
                cell.font = Font(name="Calibri", size=10)
                if col in (4, 5, 6, 7, 8):
                    cell.number_format = "0.00"
                    cell.alignment = Alignment(horizontal="center")
                if col == 9:
                    cell.alignment = Alignment(wrap_text=True, vertical="center")
                if col in (1, 2, 3, 10):
                    cell.alignment = Alignment(horizontal="center")
            row += 1

        last_data_row = row - 1

        table_name = _sanitize_table_name(bh, used_table_names)
        tbl = Table(displayName=table_name, ref=f"A{header_row}:K{last_data_row}")
        tbl.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        sh.add_table(tbl)

        sh.conditional_formatting.add(
            f"G{first_data_row}:G{last_data_row}",
            ColorScaleRule(
                start_type="min",
                start_color="F8696B",
                mid_type="percentile",
                mid_value=50,
                mid_color="FFEB84",
                end_type="max",
                end_color="63BE7B",
            ),
        )

        bh_overall_rec = (
            round((bh_total_lrec / bh_total_lth) * 100, 2) if bh_total_lth else 0.0
        )
        grand_total_lth += bh_total_lth
        grand_total_lrec += bh_total_lrec
        bh_summary_rows.append((bh, bh_overall_rec))

        # --- subtotal row for this borehole -----------------------------------
        sh.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        t = sh.cell(row, 1)
        t.value = f"TOTAL — {bh}"
        t.font = Font(bold=True, color=WHITE, name="Calibri", size=11)
        t.fill = PatternFill("solid", fgColor=TOTAL_RED)
        t.border = border
        t.alignment = Alignment(horizontal="center", vertical="center")

        for col, val in [(6, bh_total_lth), (7, bh_overall_rec), (8, bh_total_lrec)]:
            c = sh.cell(row, col)
            c.value = round(val, 2)
            c.number_format = "0.00"
            c.font = Font(bold=True, name="Calibri")
            c.fill = PatternFill("solid", fgColor=TOTAL_YELLOW)
            c.border = border
            c.alignment = Alignment(horizontal="center")
        for col in (9, 10, 11):
            c = sh.cell(row, col)
            c.fill = PatternFill("solid", fgColor=TOTAL_YELLOW)
            c.border = border
        row += 2  # gap before next borehole section

    # --- grand total across all boreholes (comes right after the last
    #     borehole's TOTAL row — the per-borehole BID/STATUS/DEPTH details
    #     are listed together further below) ---------------------------------
    overall_rec = (
        round((grand_total_lrec / grand_total_lth) * 100, 2) if grand_total_lth else 0.0
    )
    sh.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    gt = sh.cell(row, 1)
    gt.value = "GRAND TOTAL — ALL BOREHOLES"
    gt.font = Font(bold=True, color=WHITE, name="Calibri", size=12)
    gt.fill = PatternFill("solid", fgColor=HEADER_DARK)
    gt.border = border
    gt.alignment = Alignment(horizontal="center", vertical="center")
    for col, val in [(6, grand_total_lth), (7, overall_rec), (8, grand_total_lrec)]:
        c = sh.cell(row, col)
        c.value = round(val, 2)
        c.number_format = "0.00"
        c.font = Font(bold=True, color=WHITE, name="Calibri")
        c.fill = PatternFill("solid", fgColor=HEADER_DARK)
        c.border = border
        c.alignment = Alignment(horizontal="center")
    for col in (9, 10, 11):
        c = sh.cell(row, col)
        c.fill = PatternFill("solid", fgColor=HEADER_DARK)
        c.border = border
    last_used_row = row
    row += 2

    if warnings:
        sh.cell(row, 1).value = "Data warnings:"
        sh.cell(row, 1).font = Font(bold=True, italic=True, color="C0504D")
        row += 1
        for w in warnings[:30]:
            sh.cell(row, 1).value = w
            sh.cell(row, 1).font = Font(italic=True, size=9, color="808080")
            sh.merge_cells(
                start_row=row, start_column=1, end_row=row, end_column=N_COLS
            )
            row += 1
        if len(warnings) > 30:
            sh.cell(row, 1).value = f"... and {len(warnings) - 30} more."
            sh.cell(row, 1).font = Font(italic=True, size=9, color="808080")
            row += 1
        last_used_row = row

    # --- hidden helper table + summary chart (Recovery % per borehole) --------
    HELPER_COL = 17  # column Q
    sh.cell(4, HELPER_COL).value = "BH ID"
    sh.cell(4, HELPER_COL + 1).value = "REC.%"
    for idx, (bh, rec) in enumerate(bh_summary_rows, start=5):
        sh.cell(idx, HELPER_COL).value = bh
        sh.cell(idx, HELPER_COL + 1).value = rec
    helper_last_row = 4 + len(bh_summary_rows)
    sh.column_dimensions[get_column_letter(HELPER_COL)].hidden = True
    sh.column_dimensions[get_column_letter(HELPER_COL + 1)].hidden = True

    if bh_summary_rows:
        chart = BarChart()
        chart.type = "col"
        chart.title = "Overall Recovery % by Borehole"
        chart.y_axis.title = "REC. %"
        chart.x_axis.title = "Borehole"
        chart.height = 8
        chart.width = 18
        chart.style = 10
        data_ref = Reference(
            sh, min_col=HELPER_COL + 1, min_row=4, max_row=helper_last_row
        )
        cats_ref = Reference(sh, min_col=HELPER_COL, min_row=5, max_row=helper_last_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        sh.add_chart(chart, "M4")

    # --- auto-size columns based on actual content -----------------------------
    widths = {}
    for col in range(1, N_COLS + 1):
        letter = get_column_letter(col)
        max_len = len(str(col_heads[col - 1]))
        for r in range(1, last_used_row + 1):
            v = sh.cell(r, col).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        widths[letter] = min(max(max_len + 3, 10), 40)
    widths["I"] = min(max(widths.get("I", 20), 25), 45)  # LTYP can be long
    for col, w in widths.items():
        sh.column_dimensions[col].width = w

    sh.freeze_panes = "A5"
    sh.page_setup.orientation = "landscape"
    sh.page_setup.fitToWidth = 1
    sh.page_setup.fitToHeight = 0
    sh.print_title_rows = "1:3"

    log("Saving output workbook...")
    try:
        out.save(output_path)
    except PermissionError:
        raise ReportError(
            f"Could not save to:\n{output_path}\n\nThe file may be open in Excel. Close it and try again."
        )

    log(
        f"Done. {len(bh_order)} borehole(s), {len(groups)} seam group(s) written, {len(warnings)} warning(s)."
    )
    return {
        "boreholes": len(bh_order),
        "groups": len(groups),
        "warnings": warnings,
        "output_path": output_path,
    }


# --------------------------------------------------------------------------
# GUI
# --------------------------------------------------------------------------
class LithologyApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Lithology Summary Report Generator")
        self.geometry("680x680")
        self.minsize(640, 560)
        self.configure(bg="#F4F6F8")

        self.msg_queue = queue.Queue()
        self.status_vars = {}  # bh_id -> tk.StringVar
        self.bh_ids = []

        self._build_style()
        self._build_widgets()
        self.after(100, self._poll_queue)

    def _build_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background="#F4F6F8")
        style.configure("TLabel", background="#F4F6F8", font=("Segoe UI", 10))
        style.configure("TButton", font=("Segoe UI", 10), padding=6)
        style.configure("Accent.TButton", font=("Segoe UI", 11, "bold"))
        style.configure("TEntry", padding=4)

    def _build_widgets(self):
        header = tk.Frame(self, bg="#1F4E78", height=64)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(
            header,
            text="⛏  Lithology Summary Report Generator",
            bg="#1F4E78",
            fg="white",
            font=("Segoe UI", 16, "bold"),
        ).pack(side="left", padx=20, pady=10)

        body = ttk.Frame(self, padding=20)
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)

        ttk.Label(body, text="Input file (raw log):").grid(
            row=0, column=0, sticky="w", pady=6
        )
        self.input_var = tk.StringVar()
        ttk.Entry(body, textvariable=self.input_var, state="readonly").grid(
            row=0, column=1, sticky="ew", padx=8
        )
        ttk.Button(body, text="Browse...", command=self._browse_input).grid(
            row=0, column=2
        )

        ttk.Label(body, text="Month:").grid(row=1, column=0, sticky="w", pady=6)
        self.month_var = tk.StringVar()
        ttk.Entry(body, textvariable=self.month_var).grid(
            row=1, column=1, sticky="ew", padx=8
        )

        ttk.Label(body, text="Rig No.:").grid(row=2, column=0, sticky="w", pady=6)
        self.rig_var = tk.StringVar()
        ttk.Entry(body, textvariable=self.rig_var).grid(
            row=2, column=1, sticky="ew", padx=8
        )

        ttk.Label(body, text="Save report as:").grid(
            row=3, column=0, sticky="w", pady=6
        )
        self.output_var = tk.StringVar()
        ttk.Entry(body, textvariable=self.output_var).grid(
            row=3, column=1, sticky="ew", padx=8
        )
        ttk.Button(body, text="Browse...", command=self._browse_output).grid(
            row=3, column=2
        )

        # --- dynamic per-borehole status section ---------------------------------
        self.bh_label = ttk.Label(
            body,
            text="Borehole status (pick an input file to detect boreholes):",
            font=("Segoe UI", 10, "bold"),
        )
        self.bh_label.grid(row=4, column=0, columnspan=3, sticky="w", pady=(14, 4))

        bh_container = ttk.Frame(body)
        bh_container.grid(row=5, column=0, columnspan=3, sticky="nsew")
        body.rowconfigure(5, weight=0)

        self.bh_canvas = tk.Canvas(
            bh_container,
            height=140,
            bg="white",
            highlightthickness=1,
            highlightbackground="#CCCCCC",
        )
        bh_scroll = ttk.Scrollbar(
            bh_container, orient="vertical", command=self.bh_canvas.yview
        )
        self.bh_canvas.configure(yscrollcommand=bh_scroll.set)
        self.bh_canvas.pack(side="left", fill="both", expand=True)
        bh_scroll.pack(side="right", fill="y")

        self.bh_inner = ttk.Frame(self.bh_canvas)
        self.bh_inner_id = self.bh_canvas.create_window(
            (0, 0), window=self.bh_inner, anchor="nw"
        )
        self.bh_inner.bind(
            "<Configure>",
            lambda e: self.bh_canvas.configure(scrollregion=self.bh_canvas.bbox("all")),
        )
        self.bh_canvas.bind(
            "<Configure>",
            lambda e: self.bh_canvas.itemconfig(self.bh_inner_id, width=e.width),
        )

        # Generate button + progress bar
        action_frame = ttk.Frame(body)
        action_frame.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(14, 6))
        self.generate_btn = ttk.Button(
            action_frame,
            text="Generate Report",
            style="Accent.TButton",
            command=self._on_generate,
        )
        self.generate_btn.pack(side="left")
        self.progress = ttk.Progressbar(action_frame, mode="indeterminate")
        self.progress.pack(side="left", fill="x", expand=True, padx=12)

        ttk.Label(body, text="Log:").grid(row=7, column=0, sticky="w", pady=(6, 0))
        self.log_box = scrolledtext.ScrolledText(
            body,
            height=10,
            font=("Consolas", 9),
            state="disabled",
            bg="#0F172A",
            fg="#D1F7C4",
        )
        self.log_box.grid(row=8, column=0, columnspan=3, sticky="nsew", pady=(4, 0))
        body.rowconfigure(8, weight=1)

    # --- borehole detection / dynamic fields --------------------------------------
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select input Excel file",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not path:
            return
        self.input_var.set(path)
        if not self.output_var.get():
            base = os.path.splitext(os.path.basename(path))[0]
            folder = os.path.dirname(path)
            self.output_var.set(os.path.join(folder, f"{base}_lithology_summary.xlsx"))

        try:
            bh_ids = detect_bh_ids(path)
        except ReportError as e:
            messagebox.showerror("Could not read boreholes", str(e))
            self._populate_bh_status_fields([])
            return
        except Exception:
            messagebox.showerror("Could not read boreholes", traceback.format_exc())
            self._populate_bh_status_fields([])
            return

        self._populate_bh_status_fields(bh_ids)

    def _populate_bh_status_fields(self, bh_ids):
        for w in self.bh_inner.winfo_children():
            w.destroy()
        self.status_vars = {}
        self.bh_ids = bh_ids

        if not bh_ids:
            self.bh_label.configure(
                text="Borehole status (pick an input file to detect boreholes):"
            )
            return

        self.bh_label.configure(
            text=f"Borehole status — {len(bh_ids)} borehole(s) detected:"
        )
        status_options = ["In Progress", "Completed", "Suspended", "Abandoned"]
        for i, bh in enumerate(bh_ids):
            row_frame = ttk.Frame(self.bh_inner)
            row_frame.pack(fill="x", padx=8, pady=3)
            ttk.Label(row_frame, text=bh, width=18).pack(side="left")
            var = tk.StringVar()
            box = ttk.Combobox(
                row_frame, textvariable=var, values=status_options, width=25
            )
            box.pack(side="left", fill="x", expand=True, padx=6)
            self.status_vars[bh] = var

    def _browse_output(self):
        path = filedialog.asksaveasfilename(
            title="Save report as",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="lithology_summary.xlsx",
        )
        if path:
            self.output_var.set(path)

    def _log(self, text):
        self.msg_queue.put(("log", text))

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self.log_box.configure(state="normal")
                    self.log_box.insert("end", payload + "\n")
                    self.log_box.see("end")
                    self.log_box.configure(state="disabled")
                elif kind == "done":
                    self._on_finished(payload)
                elif kind == "error":
                    self._on_error(payload)
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    def _on_generate(self):
        input_path = self.input_var.get().strip()
        output_path = self.output_var.get().strip()
        month = self.month_var.get().strip()
        rig_no = self.rig_var.get().strip()

        if not input_path:
            messagebox.showwarning(
                "Missing input", "Please choose an input Excel file."
            )
            return
        if not output_path:
            messagebox.showwarning(
                "Missing output", "Please choose where to save the report."
            )
            return
        if not month or not rig_no:
            messagebox.showwarning(
                "Missing details", "Please fill in Month and Rig No."
            )
            return
        if not self.bh_ids:
            messagebox.showwarning(
                "No boreholes detected",
                "Choose a valid input file so boreholes can be detected first.",
            )
            return

        missing_status = [
            bh for bh, v in self.status_vars.items() if not v.get().strip()
        ]
        if missing_status:
            if not messagebox.askyesno(
                "Missing status",
                "No status entered for: "
                + ", ".join(missing_status)
                + "\n\nContinue anyway? (they will be marked 'N/A')",
            ):
                return

        statuses = {bh: v.get().strip() for bh, v in self.status_vars.items()}

        self.generate_btn.configure(state="disabled")
        self.progress.start(12)
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

        thread = threading.Thread(
            target=self._run_generate,
            args=(input_path, output_path, month, rig_no, statuses),
            daemon=True,
        )
        thread.start()

    def _run_generate(self, input_path, output_path, month, rig_no, statuses):
        try:
            result = generate_report(
                input_path, output_path, month, rig_no, statuses, log=self._log
            )
            self.msg_queue.put(("done", result))
        except ReportError as e:
            self.msg_queue.put(("error", str(e)))
        except Exception:
            self.msg_queue.put(
                ("error", "Unexpected error:\n\n" + traceback.format_exc())
            )

    def _on_finished(self, result):
        self.progress.stop()
        self.generate_btn.configure(state="normal")
        msg = (
            f"Report generated successfully!\n\n"
            f"{result['boreholes']} borehole(s), {result['groups']} seam group(s) written."
        )
        if result["warnings"]:
            msg += f"\n{len(result['warnings'])} data warning(s) — see log / report for details."
        msg += f"\n\nSaved to:\n{result['output_path']}"
        messagebox.showinfo("Success", msg)

    def _on_error(self, message):
        self.progress.stop()
        self.generate_btn.configure(state="normal")
        self._log("ERROR: " + message)
        messagebox.showerror("Report generation failed", message)


if __name__ == "__main__":
    app = LithologyApp()
    app.mainloop()
