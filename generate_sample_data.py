import random
from datetime import date, timedelta
from pathlib import Path
import pandas as pd

random.seed(42)
OUT = Path(__file__).parent / "input_raw"
OUT.mkdir(exist_ok=True)
PROCESSES = {"Claims": 220, "Billing": 300, "Collections": 180, "Onboarding": 90}

def days(start, end):
    d = start
    while d <= end:
        if d.weekday() < 5:
            yield d
        d += timedelta(days=1)

def make_rows(region, scale):
    rows = []
    for d in days(date(2026, 10, 1), date(2026, 11, 25)):
        for p, base in PROCESSES.items():
            rec = int(base * scale * random.uniform(0.85, 1.15))
            proc = int(rec * random.uniform(0.92, 1.04))
            err = int(proc * random.uniform(0.004, 0.035))
            sla = int(proc * random.uniform(0.90, 0.995))
            rows.append([d, p, region, rec, proc, err, sla])
    return rows

def inject_mess(rows):
    rows = [list(r) for r in rows]
    for i in random.sample(range(len(rows)), 4):
        rows[i][1] = random.choice([rows[i][1].upper(), rows[i][1].lower() + " ", " " + rows[i][1]])
    for i in random.sample(range(len(rows)), 2):
        rows[i][3] = "N/A"
    rows[random.randrange(len(rows))][4] = -15
    j = random.randrange(len(rows)); rows[j][5] = rows[j][4] + 40
    dups = [list(rows[i]) for i in random.sample(range(len(rows)), 3)]
    rows += dups
    rows.insert(random.randrange(len(rows)), [None] * 7)
    return rows

# Site 1: Chennai CSV, dd-mm-yyyy
r = inject_mess(make_rows("Chennai", 1.0))
df = pd.DataFrame(r, columns=["Date", "Process", "Region", "Received", "Processed", "Errors", "Within_SLA"])
df["Date"] = df["Date"].apply(lambda x: x.strftime("%d-%m-%Y") if x else None)
df.to_csv(OUT / "ops_chennai.csv", index=False)

# Site 2: Pune XLSX, different headers, ISO dates, one bad date
r = inject_mess(make_rows("Pune", 0.8))
df = pd.DataFrame(r, columns=["Report Date", "Process Name", "Site", "Txn Received", "Txn Processed", "Error Count", "SLA Met"])
df["Report Date"] = df["Report Date"].apply(lambda x: x.strftime("%Y-%m-%d") if x else None)
df.loc[5, "Report Date"] = "2026-10-31x"
df.to_excel(OUT / "ops_pune.xlsx", index=False)

# Site 3: Hyderabad CSV, dd/mm/yyyy, another header set
r = inject_mess(make_rows("Hyderabad", 0.6))
df = pd.DataFrame(r, columns=["Date", "Team", "Location", "Volume Received", "Volume Processed", "Defects", "Txns Within SLA"])
df["Date"] = df["Date"].apply(lambda x: x.strftime("%d/%m/%Y") if x else None)
df.to_csv(OUT / "ops_hyderabad.csv", index=False)

print("Sample raw files written to", OUT)