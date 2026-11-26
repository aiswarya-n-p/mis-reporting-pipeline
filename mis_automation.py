import re
from datetime import datetime
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
import base64
from email.message import EmailMessage
from io import BytesIO
import argparse
import logging
import time
# The 7 standard column names we want in every file
CANON = ["date", "process", "region", "received", "processed", "errors", "within_sla"]

# Every header variant we have seen -> its standard name
HEADER_MAP = {
    "date": "date", "report_date": "date",
    "process": "process", "process_name": "process", "team": "process",
    "region": "region", "site": "region", "location": "region",
    "received": "received", "txn_received": "received", "volume_received": "received",
    "processed": "processed", "txn_processed": "processed", "volume_processed": "processed",
    "errors": "errors", "error_count": "errors", "defects": "errors",
    "within_sla": "within_sla", "sla_met": "within_sla", "txns_within_sla": "within_sla",
}


def clean_header(col):
    """'Txn Received ' -> 'txn_received' (lowercase, spaces become underscores)."""
    return re.sub(r"[^a-z0-9]+", "_", str(col).strip().lower()).strip("_")


def load_raw(input_dir):
    """Read every CSV/XLSX file, standardise headers, and stack them into one table."""
    frames = []
    for f in sorted(Path(input_dir).iterdir()):
        if f.suffix.lower() == ".csv":
            df = pd.read_csv(f, dtype=str)
        elif f.suffix.lower() == ".xlsx":
            df = pd.read_excel(f, dtype=str)
        else:
            continue

        df.columns = [clean_header(c) for c in df.columns]
        df = df.rename(columns=HEADER_MAP)

        missing = set(CANON) - set(df.columns)
        if missing:
            raise ValueError(f"{f.name} is missing columns: {missing}")

        df = df[CANON].copy()
        df["source"] = f.name
        df["src_row"] = range(2, len(df) + 2)   # row number as seen in Excel
        frames.append(df)
        print(f"Loaded {f.name}: {len(df)} rows")

    return pd.concat(frames, ignore_index=True)
DATE_FORMATS = ["%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%b-%Y", "%Y-%m-%d %H:%M:%S"]
PROCESSES = ["Claims", "Billing", "Collections", "Onboarding"]
PROC_MAP = {p.lower(): p for p in PROCESSES}   # 'claims' -> 'Claims'


def parse_date(v):
    """Try each known date format; return NaT (missing date) if none fits."""
    if pd.isna(v):
        return pd.NaT
    for fmt in DATE_FORMATS:
        try:
            return pd.Timestamp(datetime.strptime(str(v).strip(), fmt))
        except ValueError:
            continue
    return pd.NaT


def to_num(v):
    """'1,250' -> 1250.0 ; 'N/A' or blank -> NaN (missing number)."""
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return float("nan")


def standardise(raw):
    """Make values consistent. Bad values become missing; we do NOT delete rows yet."""
    df = raw.copy()
    before = raw["process"]

    df["date"] = df["date"].apply(parse_date)
    df["process"] = df["process"].apply(lambda v: PROC_MAP.get(str(v).strip().lower()))
    df["region"] = df["region"].str.strip().str.title()
    for c in ["received", "processed", "errors", "within_sla"]:
        df[c] = df[c].apply(to_num)

    fixed = ((before != df["process"]) & df["process"].notna()).sum()
    print(f"\nProcess names corrected (case/spaces): {fixed}")
    return df
NUM_COLS = ["received", "processed", "errors", "within_sla"]


def validate(df):
    """Apply business rules. Returns clean data, a log of every issue, and counts per file."""
    log = []
    stats = {s: {"raw": 0, "blank": 0, "invalid": 0, "dup": 0} for s in df["source"].unique()}
    keep = []

    for r in df.itertuples(index=False):
        st = stats[r.source]
        st["raw"] += 1

        # Rule 1: blank row
        if all(pd.isna(getattr(r, c)) for c in CANON):
            st["blank"] += 1
            log.append([r.source, r.src_row, "-", "Blank row", "Removed"])
            continue

        # Rule 2: missing / unreadable / negative values
        problems = []
        if pd.isna(r.date):
            problems.append(("date", "Missing or unreadable date"))
        if pd.isna(r.process):
            problems.append(("process", "Unknown process name"))
        if pd.isna(r.region):
            problems.append(("region", "Missing region"))
        for c in NUM_COLS:
            v = getattr(r, c)
            if pd.isna(v):
                problems.append((c, "Missing or non-numeric value"))
            elif v < 0:
                problems.append((c, f"Negative value ({v:g})"))

        # Rule 3: logic checks (only if the numbers are usable)
        if not problems:
            if r.errors > r.processed:
                problems.append(("errors", "Errors exceed processed volume"))
            if r.within_sla > r.processed:
                problems.append(("within_sla", "SLA count exceeds processed volume"))

        if problems:
            st["invalid"] += 1
            for field, issue in problems:
                log.append([r.source, r.src_row, field, issue, "Row excluded"])
            continue

        keep.append(r._asdict())

    clean = pd.DataFrame(keep)

    # Rule 4: duplicates (keep the first)
    dup = clean.duplicated(subset=["date", "process", "region"], keep="first")
    for row in clean[dup].itertuples():
        stats[row.source]["dup"] += 1
        log.append([row.source, row.src_row, "date/process/region", "Duplicate record", "Removed (first kept)"])
    clean = clean[~dup].sort_values(["date", "process", "region"]).reset_index(drop=True)
    clean[NUM_COLS] = clean[NUM_COLS].astype(int)

    return clean, log, stats
def build_workbook(clean, log, stats, path, report_date=None):
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    daily = wb.create_sheet("Daily")
    weekly = wb.create_sheet("Weekly")
    monthly = wb.create_sheet("Monthly")
    data = wb.create_sheet("Data")
    n = len(clean)
    bold = Font(bold=True)

    def rng(col):                      # e.g. Data!$D$2:$D$468
        return f"Data!${col}$2:${col}${n + 1}"

    # ---- Data sheet: clean rows + two helper formula columns ----
    data.append(["Date", "Process", "Region", "Received", "Processed",
                 "Errors", "Within_SLA", "Source", "Week_Start", "Month"])
    for i, r in enumerate(clean.itertuples(index=False), start=2):
        data.append([r.date.to_pydatetime(), r.process, r.region,
                     int(r.received), int(r.processed), int(r.errors), int(r.within_sla),
                     r.source,
                     f"=A{i}-WEEKDAY(A{i},2)+1",       # Monday of that week
                     f'=TEXT(A{i},"yyyymm")'])          # month key, e.g. 202611
        data.cell(row=i, column=1).number_format = "dd-mmm-yyyy"
        data.cell(row=i, column=9).number_format = "dd-mmm-yyyy"
    for c in data[1]:
        c.font = bold

    # ---- Dashboard inputs: change B3 and everything refreshes ----
    dash["A1"] = "MIS Dashboard"
    dash["A1"].font = Font(bold=True, size=14)
    report_date = report_date if report_date is not None else clean["date"].max()
    dash["A3"], dash["B3"] = "Report date", report_date.to_pydatetime()
    dash["A4"], dash["B4"] = "Week start (Mon)", "=B3-WEEKDAY(B3,2)+1"
    dash["A5"], dash["B5"] = "Month key", '=TEXT(B3,"yyyymm")'
    dash["A6"], dash["B6"] = "Month label", '=TEXT(B3,"mmmm yyyy")'
    for c in ("B3", "B4"):
        dash[c].number_format = "dd-mmm-yyyy"
    dash.column_dimensions["A"].width = 18
    for c in "BCD":
        dash.column_dimensions[c].width = 16

    # ---- One layout, reused for Daily / Weekly / Monthly ----
    heads = ["Process", "Received", "Processed", "Errors", "Within SLA",
             "Productivity %", "Accuracy %", "SLA %", "Backlog"]

    def period_sheet(ws, title, crit_col, key_cell, label_formula):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"], ws["B2"], ws["C2"] = "Period key", key_cell, label_formula
        ws["B2"].alignment = Alignment(horizontal="left")
        if crit_col != "J":                          # Daily & Weekly keys are dates
            ws["B2"].number_format = "dd-mmm-yyyy"
        for j, h in enumerate(heads, start=1):
            ws.cell(row=4, column=j, value=h).font = bold
        for i, p in enumerate(PROCESSES):
            r = 5 + i
            ws.cell(row=r, column=1, value=p)
            for j, col in enumerate("DEFG"):
                ws.cell(row=r, column=2 + j,
                        value=f"=SUMIFS({rng(col)},{rng(crit_col)},$B$2,{rng('B')},$A{r})")
        total = 5 + len(PROCESSES)                    # row 9
        ws.cell(row=total, column=1, value="Total").font = bold
        for j in range(2, 6):
            L = chr(64 + j)
            ws.cell(row=total, column=j, value=f"=SUM({L}5:{L}{total - 1})").font = bold
        for r in range(5, total + 1):
            ws.cell(row=r, column=6, value=f"=IFERROR(C{r}/B{r},0)").number_format = "0.0%"
            ws.cell(row=r, column=7, value=f"=IFERROR(1-D{r}/C{r},0)").number_format = "0.0%"
            ws.cell(row=r, column=8, value=f"=IFERROR(E{r}/C{r},0)").number_format = "0.0%"
            ws.cell(row=r, column=9, value=f"=B{r}-C{r}")
        ws.column_dimensions["A"].width = 16
        for c in "BCDEFGHI":
            ws.column_dimensions[c].width = 14
        return total

    period_sheet(daily, "Daily MIS Report", "A", "=Dashboard!B3",
                 '="Report date: "&TEXT(B2,"dd-mmm-yyyy")')
    period_sheet(weekly, "Weekly MIS Report", "I", "=Dashboard!B4",
                 '="Week starting "&TEXT(B2,"dd-mmm-yyyy")')
    tot = period_sheet(monthly, "Monthly MIS Report", "J", "=Dashboard!B5",
                       "=Dashboard!B6")

    # ---- Dashboard KPI table: Day | Week-to-date | Month-to-date ----
    for j, h in enumerate(["KPI", "Day", "Week-to-date", "Month-to-date"], start=1):
        dash.cell(row=9, column=j, value=h).font = bold
    kpis = [("Received", "B", "#,##0"), ("Processed", "C", "#,##0"), ("Errors", "D", "#,##0"),
            ("Productivity %", "F", "0.0%"), ("Accuracy %", "G", "0.0%"),
            ("SLA %", "H", "0.0%"), ("Backlog", "I", "#,##0")]
    for i, (name, col, fmt) in enumerate(kpis):
        r = 10 + i
        dash.cell(row=r, column=1, value=name)
        for j, sheet in enumerate(["Daily", "Weekly", "Monthly"]):
            dash.cell(row=r, column=2 + j, value=f"={sheet}!{col}{tot}").number_format = fmt

    # ---- Targets (editable inputs: blue text, yellow fill) ----
    input_fill = PatternFill("solid", fgColor="FFFF99")
    dash["D3"], dash["E3"] = "Accuracy target", 0.98
    dash["D4"], dash["E4"] = "SLA target", 0.95

    for c in ("E3", "E4"):
        dash[c].number_format = "0.0%"
        dash[c].font = Font(color="0000FF")
        dash[c].fill = input_fill
    dash["B3"].font = Font(color="0000FF")
    dash["B3"].fill = input_fill
    dash["D3"].font = dash["D4"].font = bold
    dash.column_dimensions["E"].width = 12

    # ---- Red / green flags against the targets ----
    red = PatternFill("solid", bgColor="F8CBAD", fgColor="F8CBAD")
    green = PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE")
    for cells, target in (("B14:D14", "$E$3"), ("B15:D15", "$E$4")):   # Accuracy row, SLA row
        dash.conditional_formatting.add(cells, CellIsRule(operator="lessThan", formula=[target], fill=red))
        dash.conditional_formatting.add(cells, CellIsRule(operator="greaterThanOrEqual", formula=[target], fill=green))

    # ---- Chart 1: Received vs Processed by process (month-to-date) ----
    bar = BarChart()
    bar.type = "col"
    bar.title = "Month-to-date: Received vs Processed"
    bar.add_data(Reference(monthly, min_col=2, max_col=3, min_row=4, max_row=8), titles_from_data=True)
    bar.set_categories(Reference(monthly, min_col=1, min_row=5, max_row=8))
    bar.y_axis.title = "Transactions"
    bar.height, bar.width = 8, 14

    # ---- Chart 2: share of processed volume by process ----
    pie = PieChart()
    pie.title = "Month-to-date: Share of Processed Volume"
    pie.add_data(Reference(monthly, min_col=3, min_row=4, max_row=8), titles_from_data=True)
    pie.set_categories(Reference(monthly, min_col=1, min_row=5, max_row=8))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLeaderLines = False
    pie.height, pie.width = 8, 11

    # Settings that stop Excel from drawing titles over the chart or hiding axes
    for ch in (bar, pie):
        ch.roundedCorners = False
        ch.legend.overlay = False
        ch.legend.position = "b"
        ch.title.overlay = False
    bar.x_axis.delete = False
    bar.y_axis.delete = False

    dash.add_chart(bar, "A19")
    dash.add_chart(pie, "H19")
    # ---- Reconciliation tab ----
    rec = wb.create_sheet("Reconciliation")
    rec["A1"] = "Reconciliation: source files vs consolidated data"
    rec["A1"].font = Font(bold=True, size=14)
    rec_heads = ["Source file", "Raw rows", "Blank rows", "Invalid rows",
                 "Duplicates", "Expected clean", "Clean in Data", "Difference", "Status"]
    for j, h in enumerate(rec_heads, start=1):
        rec.cell(row=3, column=j, value=h).font = bold

    for i, (src, st) in enumerate(stats.items()):
        r = 4 + i
        rec.cell(row=r, column=1, value=src)
        for j, k in enumerate(["raw", "blank", "invalid", "dup"], start=2):
            c = rec.cell(row=r, column=j, value=st[k])
            c.font = Font(color="0000FF")                      # blue = counted by Python
        rec.cell(row=r, column=6, value=f"=B{r}-C{r}-D{r}-E{r}")
        rec.cell(row=r, column=7, value=f"=COUNTIF({rng('H')},A{r})")
        rec.cell(row=r, column=8, value=f"=G{r}-F{r}")
        rec.cell(row=r, column=9, value=f'=IF(H{r}=0,"OK","CHECK")')

    last = 3 + len(stats)
    tr = last + 1
    rec.cell(row=tr, column=1, value="Total").font = bold
    for j in range(2, 9):
        L = chr(64 + j)
        rec.cell(row=tr, column=j, value=f"=SUM({L}4:{L}{last})").font = bold
    rec.cell(row=tr, column=9, value=f'=IF(H{tr}=0,"OK","CHECK")').font = bold

    # Cross-checks: does the report total equal a direct total from Data?
    c0 = tr + 3
    rec.cell(row=c0 - 1, column=1, value="Cross-checks (report total vs direct total from Data)").font = bold
    for j, h in enumerate(["Check", "Report value", "Direct from Data", "Difference", "Status"], start=1):
        rec.cell(row=c0, column=j, value=h).font = bold
    checks = [
        ("Daily processed", "=Daily!C9", f"=SUMIFS({rng('E')},{rng('A')},Dashboard!B3)"),
        ("Weekly processed", "=Weekly!C9", f"=SUMIFS({rng('E')},{rng('I')},Dashboard!B4)"),
        ("Monthly processed", "=Monthly!C9", f"=SUMIFS({rng('E')},{rng('J')},Dashboard!B5)"),
    ]
    for i, (name, a, b) in enumerate(checks):
        r = c0 + 1 + i
        rec.cell(row=r, column=1, value=name)
        rec.cell(row=r, column=2, value=a)
        rec.cell(row=r, column=3, value=b)
        rec.cell(row=r, column=4, value=f"=B{r}-C{r}")
        rec.cell(row=r, column=5, value=f'=IF(D{r}=0,"OK","CHECK")')

    rec.cell(row=c0 + 5, column=1,
             value="Blue numbers are counts captured by the Python pipeline (the audit baseline). Everything else is a live formula.")
    rec.cell(row=c0 + 5, column=1).font = Font(italic=True, color="808080")
    rec.column_dimensions["A"].width = 28
    for c in "BCDEFGHI":
        rec.column_dimensions[c].width = 15
    rec.conditional_formatting.add(f"I4:I{tr}", CellIsRule(operator="equal", formula=['"CHECK"'], fill=red))
    rec.conditional_formatting.add(f"E{c0 + 1}:E{c0 + 3}", CellIsRule(operator="equal", formula=['"CHECK"'], fill=red))

    # ---- DQ_Log tab ----
    dql = wb.create_sheet("DQ_Log")
    for j, h in enumerate(["Source file", "Row in source", "Field", "Issue found", "Action taken"], start=1):
        dql.cell(row=1, column=j, value=h).font = bold
    for row in log:
        dql.append(row)
    for col, w in zip("ABCDE", [20, 14, 20, 40, 24]):
        dql.column_dimensions[col].width = w
    dql.freeze_panes = "A2"
    wb.save(path)
def kpi_table(frame, title):
    """Small HTML table of KPIs by process for the email body."""
    g = frame.groupby("process")[NUM_COLS].sum().reindex(PROCESSES).fillna(0)

    def pct(a, b):
        return f"{a / b * 100:.1f}%" if b else "-"

    rows = ""
    for p, r in g.iterrows():
        rows += (f"<tr><td>{p}</td><td align=right>{int(r.received):,}</td>"
                 f"<td align=right>{int(r.processed):,}</td>"
                 f"<td align=right>{pct(r.processed - r.errors, r.processed)}</td>"
                 f"<td align=right>{pct(r.within_sla, r.processed)}</td></tr>")
    t = g.sum()
    rows += (f"<tr style='font-weight:bold;background:#D9E2F3'><td>Total</td>"
             f"<td align=right>{int(t.received):,}</td><td align=right>{int(t.processed):,}</td>"
             f"<td align=right>{pct(t.processed - t.errors, t.processed)}</td>"
             f"<td align=right>{pct(t.within_sla, t.processed)}</td></tr>")
    return (f"<h4>{title}</h4>"
            "<table border=1 cellpadding=5 cellspacing=0 style='border-collapse:collapse;font-family:Arial;font-size:12px'>"
            "<tr style='background:#1F3864;color:#fff'><th>Process</th><th>Received</th>"
            "<th>Processed</th><th>Accuracy</th><th>SLA</th></tr>" + rows + "</table>")


def make_charts(frame):
    """Return (bar_png_bytes, pie_png_bytes) for the month-to-date data."""
    import matplotlib
    matplotlib.use("Agg")                      # draw to memory, no pop-up window
    import matplotlib.pyplot as plt

    g = frame.groupby("process")[NUM_COLS].sum().reindex(PROCESSES).fillna(0)

    fig, ax = plt.subplots(figsize=(5.5, 3))
    x = list(range(len(g)))
    ax.bar([i - 0.2 for i in x], g.received, 0.4, label="Received", color="#8FAADC")
    ax.bar([i + 0.2 for i in x], g.processed, 0.4, label="Processed", color="#1F3864")
    ax.set_xticks(x)
    ax.set_xticklabels(g.index)
    ax.legend()
    ax.set_title("Month-to-date: Received vs Processed")
    ax.spines[["top", "right"]].set_visible(False)
    buf1 = BytesIO()
    fig.tight_layout()
    fig.savefig(buf1, format="png", dpi=110)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(3.6, 3))
    ax.pie(g.processed, labels=g.index, autopct="%1.0f%%", textprops={"fontsize": 8},
           colors=["#1F3864", "#2F5597", "#8FAADC", "#D9E2F3"])
    ax.set_title("Share of Processed Volume")
    buf2 = BytesIO()
    fig.tight_layout()
    fig.savefig(buf2, format="png", dpi=110)
    plt.close(fig)
    return buf1.getvalue(), buf2.getvalue()


def build_email(clean, report_date, xlsx_path, out_dir):
    day = clean[clean["date"] == report_date]
    mtd = clean[(clean["date"].dt.to_period("M") == report_date.to_period("M"))
                & (clean["date"] <= report_date)]
    bar_png, pie_png = make_charts(mtd)

    html = f"""<html><body style='font-family:Arial;font-size:13px'>
<p>Hi Team,</p>
<p>Please find the reconciled MIS report for <b>{report_date:%d-%b-%Y}</b> attached.
Source files were reconciled to the consolidated data (see the Reconciliation tab).</p>
{kpi_table(day, 'Daily snapshot')}
{kpi_table(mtd, 'Month-to-date')}
<p><img src='cid:bar'> <img src='cid:pie'></p>
<p>Regards,<br>Aiswarya</p></body></html>"""

    msg = EmailMessage()
    msg["Subject"] = f"MIS Report - {report_date:%d-%b-%Y}"
    msg["From"] = "your.name@example.com"
    msg["To"] = "manager@example.com"
    msg["X-Unsent"] = "1"                      # opens as an editable draft in Outlook
    msg.set_content("Please open this email in an HTML-capable client. Workbook attached.")
    msg.add_alternative(html, subtype="html")
    html_part = msg.get_payload()[1]
    html_part.add_related(bar_png, "image", "png", cid="<bar>")
    html_part.add_related(pie_png, "image", "png", cid="<pie>")
    msg.add_attachment(Path(xlsx_path).read_bytes(), maintype="application",
                       subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       filename=Path(xlsx_path).name)

    eml_path = Path(out_dir) / f"MIS_Email_{report_date:%Y%m%d}.eml"
    eml_path.write_bytes(bytes(msg))

    # Preview you can open in any browser (images embedded directly)
    b64 = lambda b: "data:image/png;base64," + base64.b64encode(b).decode()
    preview = html.replace("cid:bar", b64(bar_png)).replace("cid:pie", b64(pie_png))
    (Path(out_dir) / "email_preview.html").write_text(preview, encoding="utf-8")
    return eml_path
def main():
    ap = argparse.ArgumentParser(description="Automated MIS report pipeline")
    ap.add_argument("--input", default="input_raw", help="folder with raw files")
    ap.add_argument("--output", default="output", help="folder for the results")
    ap.add_argument("--report-date", help="YYYY-MM-DD (default: latest date in the data)")
    args = ap.parse_args()

    out = Path(args.output)
    out.mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s",
                        handlers=[logging.StreamHandler(),
                                  logging.FileHandler(out / "pipeline.log", encoding="utf-8")])
    start = time.perf_counter()

    raw = load_raw(args.input)
    df = standardise(raw)
    clean, log, stats = validate(df)
    logging.info("Raw rows %d -> clean rows %d | issues logged: %d", len(raw), len(clean), len(log))

    report_date = pd.Timestamp(args.report_date) if args.report_date else clean["date"].max()
    if report_date not in set(clean["date"]):
        logging.warning("No data for %s (weekend or holiday?). Daily report will be empty.", report_date.date())

    xlsx = out / "MIS_Report.xlsx"
    try:
        clean.to_csv(out / "clean_data.csv", index=False)
        pd.DataFrame(log, columns=["source", "row", "field", "issue", "action"]).to_csv(out / "dq_log.csv", index=False)
        build_workbook(clean, log, stats, xlsx, report_date)
    except PermissionError:
        raise SystemExit("A file in the output folder is open in Excel. Close it and run again.")
    eml = build_email(clean, report_date, xlsx, out)

    logging.info("Workbook: %s | Email draft: %s", xlsx, eml)
    logging.info("Pipeline finished in %.1f seconds", time.perf_counter() - start)


if __name__ == "__main__":
    main()