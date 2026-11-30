"""
UPI analytics pipeline.

Run from the project folder:   python pipeline.py

What it does, in one command:
  1. Loads the NPCI monthly and app-wise Excel files (plus manual_months.csv)
  2. Cleans them and runs data-quality checks
  3. Stops with a clear message if any check fails (so a bad file never reaches the dashboard)
  4. Rebuilds the SQLite star schema (upi.db) and the CSVs used by Power BI
"""
import argparse
import datetime as dt
import glob
import os
import re
import sqlite3
import sys
import time

import pandas as pd

# ---------------------------------------------------------------- settings
MONTHLY_GLOB = "upi-analytics-data-raw/Data/raw/*.xlsx"
APPS_GLOB = "upi-analytics-data-raw/Apps/*.xlsx"
MANUAL_FILE = "manual_months.csv"
DB_FILE = "upi.db"
EXPORT_DIR = "powerbi_data"
LOG_FILE = "pipeline_log.txt"
RENAME_APPS = {"super.money": "Super money"}
MAX_APP_GAP_PCT = 3.0      # app totals may sit this far below NPCI's headline total
MAX_MOM_CHANGE_PCT = 30.0  # a month-on-month move bigger than this is treated as a data error
MONTHLY_COLS = ["month", "volume_mn", "avg_daily_volume_mn", "value_cr", "avg_daily_value_cr"]
NUM_COLS = MONTHLY_COLS[1:]

LOG, CHECKS = [], []


def log(msg):
    print(msg)
    LOG.append(msg)


def check(name, ok, detail=""):
    CHECKS.append((name, bool(ok), detail))
    log(f"  [{'PASS' if ok else 'FAIL'}] {name}" + (f" - {detail}" if detail else ""))


# ---------------------------------------------------------------- helpers
def to_num(series):
    return pd.to_numeric(series.astype(str).str.replace(",", ""), errors="coerce")


def parse_month(x):
    if isinstance(x, (pd.Timestamp, dt.datetime)):
        return pd.Timestamp(x).replace(day=1)
    s = str(x).strip()
    for fmt in ("%B-%Y", "%b-%Y", "%b-%y", "%B-%y"):
        try:
            return pd.to_datetime(s, format=fmt)
        except ValueError:
            continue
    return pd.NaT


# ---------------------------------------------------------------- monthly data
def read_monthly_file(path):
    raw = pd.read_excel(path, header=None)
    is_header = raw.apply(lambda r: r.astype(str).str.contains("Month", case=False).any(), axis=1)
    hdr = raw.index[is_header][0]
    df = raw.iloc[hdr + 1:, :5].copy()
    df.columns = MONTHLY_COLS
    return df


def clean_monthly(df, source):
    df = df.copy()
    df["month"] = df["month"].apply(parse_month)
    for c in NUM_COLS:
        df[c] = to_num(df[c])
    df = df.dropna(subset=["month"])
    df["source"] = source
    return df


def load_monthly(today):
    files = sorted(glob.glob(MONTHLY_GLOB))
    if not files:
        log(f"ERROR: no monthly files found at {MONTHLY_GLOB}")
        return None
    frames = [clean_monthly(read_monthly_file(f), "NPCI download") for f in files]
    if os.path.exists(MANUAL_FILE):
        man = pd.read_csv(MANUAL_FILE, dtype=str).iloc[:, :5]
        man.columns = MONTHLY_COLS
        frames.append(clean_monthly(man, "NPCI website (manual)"))
    m = pd.concat(frames, ignore_index=True)
    log(f"Monthly: {len(files)} NPCI files" + (" + manual_months.csv" if os.path.exists(MANUAL_FILE) else ""))

    # a month that appears in both sources must carry the same number
    dup = m[m.duplicated("month", keep=False)]
    if len(dup):
        g = dup.groupby("month")["volume_mn"].agg(["min", "max"])
        check("Months in both sources agree", ((g["max"] / g["min"]) < 1.001).all(),
              f"{len(g)} overlapping months")
    else:
        check("Months in both sources agree", True, "no overlap")

    m = m.drop_duplicates("month").sort_values("month").reset_index(drop=True)

    # NPCI publishes a month's final figures after it ends, so drop the current (partial) month
    cutoff = today.replace(day=1).normalize()
    partial = m[m["month"] >= cutoff]
    if len(partial):
        log(f"  dropped partial month(s): {', '.join(partial['month'].dt.strftime('%b %Y'))}")
    return m[m["month"] < cutoff].reset_index(drop=True)


def check_monthly(m):
    full = pd.date_range(m["month"].min(), m["month"].max(), freq="MS")
    missing = full.difference(m["month"])
    detail = f"{len(m)} of {len(full)} months present"
    if len(missing):
        detail += "; missing " + ", ".join(d.strftime("%b %Y") for d in missing)
    check("No missing months", len(missing) == 0, detail)
    check("No null values (monthly)", int(m[NUM_COLS].isna().sum().sum()) == 0)
    check("All monthly values positive", bool((m[NUM_COLS] > 0).all().all()))
    mom = (m["volume_mn"].pct_change().abs() * 100).dropna()
    check(f"Month-on-month change within {MAX_MOM_CHANGE_PCT:.0f}%", bool((mom <= MAX_MOM_CHANGE_PCT).all()),
          f"largest move {mom.max():.1f}%")


def add_metrics(m):
    d = m.sort_values("month").reset_index(drop=True).copy()
    d["mom_pct"] = d["volume_mn"].pct_change() * 100
    d["yoy_pct"] = d["volume_mn"].pct_change(12) * 100
    d["avg_ticket_rs"] = d["value_cr"] * 10 / d["volume_mn"]
    return d


# ---------------------------------------------------------------- app data
def read_app_file(path):
    raw = pd.read_excel(path, header=None)
    mon = re.search(r"\((\w+)'(\d{2})\)", str(raw.iloc[0, 0]))
    if not mon:
        raise ValueError("month not found in the sheet title")
    month = pd.to_datetime(f"{mon.group(1)[:3]} 20{mon.group(2)}", format="%b %Y")

    # NPCI added an 'On-us' block in newer files, so find the Total columns by header text
    tot = None
    for r in range(4):
        for i, v in enumerate(raw.iloc[r].tolist()):
            if str(v).strip().lower() == "total":
                tot = i
    if tot is None:
        raise ValueError("no 'Total' column found")
    start = raw.index[pd.to_numeric(raw.iloc[:, 0], errors="coerce") == 1][0]

    df = raw.iloc[start:, [1, tot, tot + 1]].copy()
    df.columns = ["app_raw", "volume_mn", "value_cr"]
    df["volume_mn"] = to_num(df["volume_mn"])
    df["value_cr"] = to_num(df["value_cr"])
    df = df.dropna(subset=["app_raw", "volume_mn"])
    df["app_type"] = df["app_raw"].astype(str).str.contains("#").map({True: "TPAP", False: "Bank/Other"})
    df["app"] = df["app_raw"].astype(str).str.replace("#", "", regex=False).str.strip().replace(RENAME_APPS)
    df = df[df["app"].str.lower() != "total"]
    df["month"] = month
    return df[["month", "app", "app_type", "volume_mn", "value_cr"]]


def load_apps():
    files = sorted(glob.glob(APPS_GLOB))
    parts, failed = [], []
    for f in files:
        try:
            parts.append(read_app_file(f))
        except Exception as e:  # keep going, report at the end
            failed.append(f"{os.path.basename(f)} ({e})")
    log(f"Apps: {len(parts)} of {len(files)} files loaded")
    if not parts:
        return None, failed
    apps = pd.concat(parts, ignore_index=True).sort_values(["month", "app"]).reset_index(drop=True)
    apps["share_pct"] = apps["volume_mn"] / apps.groupby("month")["volume_mn"].transform("sum") * 100
    return apps, failed


def check_apps(apps, failed, m):
    check("All app files parsed", not failed, "; ".join(failed) if failed else "")
    check("No null values (apps)", int(apps[["volume_mn", "value_cr"]].isna().sum().sum()) == 0)
    need = {"PhonePe", "Google Pay"}
    bad = [mth.strftime("%b %Y") for mth, g in apps.groupby("month") if not need <= set(g["app"])]
    check("PhonePe and Google Pay present every month", not bad, ", ".join(bad))

    tot = apps.groupby("month")["volume_mn"].sum()
    head = m.set_index("month")["volume_mn"]
    outside = tot.index.difference(head.index)
    check("App months covered by monthly series", len(outside) == 0,
          ", ".join(d.strftime("%b %Y") for d in outside))
    common = tot.index.intersection(head.index)
    gap = ((1 - tot[common] / head[common]) * 100).abs()
    check(f"App totals within {MAX_APP_GAP_PCT:.0f}% of NPCI headline",
          bool((gap <= MAX_APP_GAP_PCT).all()) if len(gap) else False,
          f"largest gap {gap.max():.2f}%" if len(gap) else "no overlapping months")


# ---------------------------------------------------------------- outputs
def build_tables(d, apps):
    dim_date = d[["month"]].copy()
    dim_date["date_id"] = dim_date["month"].dt.strftime("%Y%m%d").astype(int)
    dim_date["year"] = dim_date["month"].dt.year
    dim_date["month_num"] = dim_date["month"].dt.month
    fy = dim_date["year"].where(dim_date["month_num"] >= 4, dim_date["year"] - 1)
    dim_date["fiscal_year"] = "FY" + (fy % 100).astype(str).str.zfill(2) + "-" + ((fy + 1) % 100).astype(str).str.zfill(2)
    dim_date["month_start"] = dim_date["month"].dt.strftime("%Y-%m-%d")
    dim_date = dim_date[["date_id", "month_start", "year", "month_num", "fiscal_year"]]

    dim_app = apps[["app", "app_type"]].drop_duplicates("app").sort_values("app").reset_index(drop=True)
    dim_app["app_id"] = dim_app.index + 1

    fact_monthly = d[["volume_mn", "value_cr", "mom_pct", "yoy_pct", "avg_ticket_rs"]].copy()
    fact_monthly["date_id"] = d["month"].dt.strftime("%Y%m%d").astype(int)

    fact_app = apps.merge(dim_app[["app", "app_id"]], on="app")
    fact_app["date_id"] = fact_app["month"].dt.strftime("%Y%m%d").astype(int)
    fact_app = fact_app[["date_id", "app_id", "volume_mn", "value_cr", "share_pct"]]
    return {"dim_date": dim_date, "dim_app": dim_app,
            "fact_upi_monthly": fact_monthly, "fact_upi_app": fact_app}


def write_outputs(m, d, apps, tables):
    m.to_csv("upi_monthly.csv", index=False)
    d.to_csv("upi_monthly_enriched.csv", index=False)
    apps.to_csv("upi_apps.csv", index=False)
    os.makedirs(EXPORT_DIR, exist_ok=True)
    with sqlite3.connect(DB_FILE) as con:
        for name, df in tables.items():
            df.to_sql(name, con, if_exists="replace", index=False)
            df.to_csv(os.path.join(EXPORT_DIR, f"{name}.csv"), index=False)
        counts_ok = all(
            pd.read_sql(f"SELECT COUNT(*) AS n FROM {name}", con)["n"][0] == len(df)
            for name, df in tables.items())
    check("SQL table row counts match the data", counts_ok,
          ", ".join(f"{n} {len(t)}" for n, t in tables.items()))


# ---------------------------------------------------------------- main
def main():
    parser = argparse.ArgumentParser(description="Refresh the UPI analytics data and database.")
    parser.add_argument("--today", help="pretend today is this date (YYYY-MM-DD); for testing")
    args = parser.parse_args()
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    start = time.time()
    today = pd.Timestamp(args.today) if args.today else pd.Timestamp.today()
    log(f"UPI pipeline run: {dt.datetime.now():%Y-%m-%d %H:%M}")

    m = load_monthly(today)
    apps, failed = load_apps()
    if m is None or apps is None:
        log("STOPPED: input files missing.")
        return finish(1, start)

    log("Data-quality checks:")
    check_monthly(m)
    check_apps(apps, failed, m)

    bad = [c for c in CHECKS if not c[1]]
    if bad:
        log(f"STOPPED: {len(bad)} of {len(CHECKS)} checks failed. Nothing was written.")
        return finish(1, start)

    d = add_metrics(m)
    write_outputs(m, d, apps, build_tables(d, apps))
    bad = [c for c in CHECKS if not c[1]]
    if bad:
        log("STOPPED: a post-write check failed.")
        return finish(1, start)

    log(f"DONE: {len(m)} months ({m['month'].min():%b %Y} to {m['month'].max():%b %Y}), "
        f"{apps['month'].nunique()} app months, {apps['app'].nunique()} apps, "
        f"{len(CHECKS)}/{len(CHECKS)} checks passed.")
    return finish(0, start)


def finish(code, start):
    log(f"Run time: {time.time() - start:.1f} seconds")
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write("\n".join(LOG) + "\n\n")
    sys.exit(code)


if __name__ == "__main__":
    main()
