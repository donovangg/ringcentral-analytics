"""
Daily phone report builder.

Usage (from the folder this script is in):
    python phone_report.py RSI_FILE RINGCENTRAL_FILE

    RSI_FILE          the Shadow/RSI "Queue Call Summary by Agent" export (.xlsx, .xls or .csv)
    RINGCENTRAL_FILE  the RingCentral "Users" export (.csv or .xlsx)

What it does:
  1. Reads both exports.
  2. Matches people by EXTENSION (RSI shows it as "Last, First (504)", RingCentral has an Ext column).
  3. Fills in the daily report, one row per person in roster.xlsx.

First run: if roster.xlsx doesn't exist, it makes a DRAFT roster with everybody it found.
Open it, pick a Position for each person (blank = left off the report), save it as roster.xlsx.
"""
import csv
import re
import sys
from collections import defaultdict
from datetime import time
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).parent
ROSTER = HERE / "roster.xlsx"
# Report sections, in order: (section name, positions shown in it, label of its total row).
# To give Tech VA its own section + total, move "Tech VA" into a new line of its own.
SECTIONS = [
    ("Pharm",     ["Pharm"],            "Total Pharmacists"),
    ("Tech",      ["Tech", "Tech VA"],  "Total Techs"),
    ("Intake",    ["Intake"],           "Total Intake"),
    ("Intake VA", ["Intake VA"],        "Total Intake VA"),
]
POSITIONS = [p for _, plist, _ in SECTIONS for p in plist]


# ---------- small helpers ----------
def read_sheets(path):
    """Return every sheet of the file as a list of rows (csv files have just one sheet)."""
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as f:
            return [[row for row in csv.reader(f)]]
    if path.suffix.lower() == ".xls":  # old Excel 97-2003 format; needs: pip install xlrd
        try:
            import xlrd
        except ImportError:
            sys.exit("To read .xls files, run:  pip install xlrd   (or re-save the file as .xlsx)")
        book = xlrd.open_workbook(path)
        return [[sh.row_values(i) for i in range(sh.nrows)] for sh in book.sheets()]
    wb = openpyxl.load_workbook(path, data_only=True)
    return [[list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets]


def read_rows(path):
    """Rows of the first sheet."""
    return read_sheets(path)[0]


def to_seconds(value):
    """'  01:08:58' or '0:00:00' or a time object -> seconds. Blank -> 0."""
    if value is None or value == "":
        return 0
    if isinstance(value, time):
        return value.hour * 3600 + value.minute * 60 + value.second
    parts = str(value).strip().split(":")
    if len(parts) != 3:
        return 0
    h, m, s = (int(float(p)) for p in parts)
    return h * 3600 + m * 60 + s


def to_time(seconds):
    seconds = int(round(seconds))
    return time(min(seconds // 3600, 23), seconds % 3600 // 60, seconds % 60)


def to_int(value):
    try:
        return int(float(str(value).strip()))
    except ValueError:
        return 0


# ---------- read RSI ----------
def read_rsi(path):
    """
    Each RSI row looks like:  ... 'Agent:', 'Last, First (504)', 'Queue', <9 column titles>,
                              <queue name>, offered, answered, pct, total talk, ...
    One agent can have several rows (one per queue), so we add them together.
    Returns ({ext: stats}, {ext: name}, report_date)
    """
    stats = defaultdict(lambda: {"offered": 0, "answered": 0, "talk_secs": 0})
    names, report_date = {}, None
    for row in read_rows(path):
        cells = ["" if c is None else str(c).strip() for c in row]
        if "Agent:" not in cells:
            continue
        i = cells.index("Agent:")
        agent = cells[i + 1]
        m = re.match(r"(.*)\((\d+)\)\s*$", agent)
        if not m:
            print(f"  WARNING: couldn't find an extension in RSI agent '{agent}', skipped")
            continue
        ext = m.group(2)
        names[ext] = m.group(1).strip()
        # data starts 10 cells after the 'Queue' title: queue name, offered, answered, pct, total talk
        q = cells.index("Queue", i)
        d = q + 10
        stats[ext]["offered"] += to_int(cells[d + 1])
        stats[ext]["answered"] += to_int(cells[d + 2])
        stats[ext]["talk_secs"] += to_seconds(row[d + 4])
        for c in cells:
            mm = re.search(r"Report Date Range:\s*(\d{4}-\d{2}-\d{2}) to (\d{4}-\d{2}-\d{2})", c)
            if mm:
                report_date = mm.groups()
    return stats, names, report_date


# ---------- read RingCentral ----------
def read_rc(path):
    """Returns ({ext: stats}, {ext: name}). Skips the blank padding rows."""
    # The RingCentral workbook can have several sheets (users, KPIs, filters...).
    # Find the sheet + header row that contains the 'Ext' column.
    rows, hdr = None, None
    for sheet in read_sheets(path):
        for i, row in enumerate(sheet[:10]):
            if "Ext" in [str(h).strip() for h in row]:
                rows, hdr = sheet, i
                break
        if rows:
            break
    if rows is None:
        sys.exit("Couldn't find a sheet with an 'Ext' column in the RingCentral file.")
    header = [str(h).strip() for h in rows[hdr]]
    col = {h: i for i, h in enumerate(header)}
    needed = ["Ext", "# Inbound", "# Outbound", "Avg. Handle Time"]
    missing = [n for n in needed if n not in col]
    if missing:
        sys.exit(f"RingCentral file is missing column(s) {missing}.\nColumns found: {header}")
    # the name column is optional (only used for display); its title varies
    name_col = next((col[h] for h in ("person", "Name", "User", "User Name", "Person") if h in col), None)
    if name_col is None:
        name_col = 0  # first column is normally the person
    stats, names = {}, {}
    for row in rows[hdr + 1:]:
        if not row or len(row) <= col["Ext"] or row[col["Ext"]] in (None, ""):
            continue
        ext = str(row[col["Ext"]]).strip().split(".")[0]
        stats[ext] = {
            "inbound": to_int(row[col["# Inbound"]]),
            "outbound": to_int(row[col["# Outbound"]]),
            "handle_secs": to_seconds(row[col["Avg. Handle Time"]]),
            "status": str(row[col["User Status"]]).strip() if "User Status" in col else "Active",
        }
        names[ext] = str(row[name_col]).strip() if len(row) > name_col and row[name_col] is not None else ""
    return stats, names


# ---------- roster ----------
def make_draft_roster(rsi_names, rc_names, rc_stats):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Roster"
    ws.append(["Ext", "Name", "Position"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for ext in sorted(set(rsi_names) | set(rc_names), key=int):
        if rc_stats.get(ext, {}).get("status") == "Deleted":
            continue  # skip deleted RingCentral users
        ws.append([int(ext), rsi_names.get(ext) or rc_names.get(ext, ""), None])
    dv = DataValidation(type="list", formula1='"' + ",".join(POSITIONS) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"C2:C{ws.max_row + 50}")
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 14
    ws.freeze_panes = "A2"
    wb.save(ROSTER)


def read_roster():
    """Returns {position: [(ext, name), ...]}"""
    wb = openpyxl.load_workbook(ROSTER, data_only=True)
    by_pos = defaultdict(list)
    for ext, name, pos in wb.worksheets[0].iter_rows(min_row=2, max_col=3, values_only=True):
        if ext is None or not pos:
            continue
        if pos not in POSITIONS:
            print(f"  WARNING: position '{pos}' for ext {ext} isn't one of {POSITIONS}, skipped")
            continue
        by_pos[pos].append((str(int(ext)), name or ""))
    return by_pos


# ---------- build the report ----------
def build_report(day, by_pos, rsi, rc, out_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    font = Font(name="Aptos Narrow", size=11)
    bold = Font(name="Aptos Narrow", size=11, bold=True)
    medium = Side(style="medium")
    ctr = Alignment(horizontal="center")

    ws["A1"] = "Daily Summary of Pharmacy Department Call Queues"
    ws["A1"].font = Font(name="Aptos Narrow", size=12, bold=True)
    ws["A2"] = day
    ws["A2"].number_format = "mm-dd-yy"
    ws["A4"], ws["H4"] = "Queue Calls Only", "All Calls (Including Queue)"
    ws.merge_cells("A4:F4")
    ws.merge_cells("H4:K4")
    top = {"C": "Calls", "D": "Calls", "E": "%", "F": "Avg", "H": "Inbound", "I": "Outbound", "J": "Avg Handle", "K": "Avg Hold"}
    bot = {"A": "Name", "B": "Position", "C": "Offered", "D": "Answd'", "E": "Answd'", "F": "Talk Time",
           "H": "Calls", "I": "Calls", "J": "Time", "K": "Time"}
    for k, v in top.items():
        ws[f"{k}5"] = v
    for k, v in bot.items():
        ws[f"{k}6"] = v
        ws[f"{k}6"].border = Border(bottom=medium)
    for cell in list(ws["A4:K6"][0]) + list(ws["A4:K6"][1]) + list(ws["A4:K6"][2]):
        cell.font, cell.alignment = bold, ctr

    r = 8
    for _, plist, total_label in SECTIONS:
        people = [(ext, name, pos) for pos in plist for ext, name in by_pos.get(pos, [])]
        if not people:
            continue
        first = r
        for ext, name, pos in people:
            s = rsi.get(ext, {"offered": 0, "answered": 0, "talk_secs": 0})
            c = rc.get(ext, {"inbound": 0, "outbound": 0, "handle_secs": 0})
            ws[f"A{r}"], ws[f"B{r}"] = name, pos
            ws[f"C{r}"], ws[f"D{r}"] = s["offered"], s["answered"]
            ws[f"E{r}"] = f"=IF(C{r}=0,0,D{r}/C{r})"
            # average talk time = total talk time / calls answered (correct across several queues)
            ws[f"F{r}"] = to_time(s["talk_secs"] / s["answered"]) if s["answered"] else to_time(0)
            ws[f"H{r}"], ws[f"I{r}"] = c["inbound"], c["outbound"]
            ws[f"J{r}"] = to_time(c["handle_secs"])
            # K (avg hold time) is not in the RingCentral export - left blank on purpose
            for k in "ACDHI":
                ws[f"{k}{r}"].number_format = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)' if k != "A" else "General"
            ws[f"E{r}"].number_format = "0%"
            for k in "FJK":
                ws[f"{k}{r}"].number_format = "h:mm:ss"
            r += 1
        last = r - 1
        ws[f"A{r}"] = total_label
        for k in "CDHI":
            ws[f"{k}{r}"] = f"=SUM({k}{first}:{k}{last})"
        ws[f"E{r}"] = f"=IF(C{r}=0,0,D{r}/C{r})"
        ws[f"E{r}"].number_format = "0%"
        for k in "ABCDEFGHIJK":
            ws[f"{k}{r}"].border = Border(top=medium)
            ws[f"{k}{r}"].font = bold
        r += 2  # blank row between sections

    for k, w in {"A": 28, "B": 11, "C": 9, "D": 9, "E": 9, "F": 11, "G": 3, "H": 9, "I": 9, "J": 11, "K": 11}.items():
        ws.column_dimensions[k].width = w
    wb.save(out_path)


# ---------- main ----------
def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    rsi_file, rc_file = sys.argv[1], sys.argv[2]

    rsi, rsi_names, date_range = read_rsi(rsi_file)
    rc, rc_names = read_rc(rc_file)

    if not ROSTER.exists():
        make_draft_roster(rsi_names, rc_names, rc)
        sys.exit(f"No roster found. I made a draft: {ROSTER}\n"
                 "Open it, pick a Position for each person, save it, and run this again.")

    if not date_range or date_range[0] != date_range[1]:
        sys.exit(f"The RSI report range is {date_range}. It needs to be a single day.")
    from datetime import datetime
    day = datetime.strptime(date_range[0], "%Y-%m-%d")

    by_pos = read_roster()
    roster_exts = {e for people in by_pos.values() for e, _ in people}

    # checks: anybody with calls who isn't on the roster?
    for ext in rsi:
        if ext not in roster_exts:
            print(f"  WARNING: RSI ext {ext} ({rsi_names[ext]}) isn't in the roster - their queue calls are NOT in the report")
    for ext, s in rc.items():
        if ext not in roster_exts and s["inbound"] + s["outbound"] > 0:
            print(f"  WARNING: RingCentral ext {ext} ({rc_names[ext]}) had calls but isn't in the roster")
    print(f"RSI report date: {day:%Y-%m-%d}. The RingCentral file has no date inside it - "
          "double-check you exported the same day.")

    out = HERE / f"Phone_Report_{day:%Y-%m-%d}.xlsx"
    build_report(day, by_pos, rsi, rc, out)
    print(f"Done: {out}")


if __name__ == "__main__":
    main()