"""
Open the workbook in Microsoft Excel (COM), recalculate it, check every formula
cell for errors, test the filters against pandas, save cached values, and
export dashboard screenshots to images/.  Windows + Excel only.
"""

import sys
import time
from pathlib import Path

import pandas as pd
import win32com.client as win32
from PIL import ImageGrab  # noqa: F401  (kept for manual debugging)

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "excel" / "SDR_Activity_Dashboard.xlsx"
IMG = ROOT / "images"
ERRORS = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?",
          -2146826288: "#NULL!", -2146826252: "#NUM!", -2146826265: "#REF!",
          -2146826273: "#VALUE!"}


def scan_errors(wb):
    bad = []
    for ws in wb.Worksheets:
        used = ws.UsedRange
        vals = used.Value
        if not isinstance(vals, tuple):
            continue
        r0, c0 = used.Row, used.Column
        for i, row in enumerate(vals):
            for j, v in enumerate(row):
                if isinstance(v, int) and v in ERRORS:
                    bad.append(f"{ws.Name}!R{r0 + i}C{c0 + j} {ERRORS[v]}")
    return bad


def export_range(ws, rng, path):
    """Copy a range as a picture and export it as PNG through a temp chart."""
    ws.Activate()
    r = ws.Range(rng)
    for attempt in range(5):
        try:
            r.CopyPicture(Appearance=1, Format=2)
            break
        except Exception:
            time.sleep(0.5)
    co = ws.ChartObjects().Add(0, 0, r.Width, r.Height)
    co.Activate()
    time.sleep(0.4)
    co.Chart.Paste()
    time.sleep(0.4)
    co.Chart.Export(str(path))
    co.Delete()


def main():
    weekly = pd.read_csv(ROOT / "data" / "sdr_weekly_summary.csv")
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    ok = True
    try:
        wb = xl.Workbooks.Open(str(XLSX))
        xl.CalculateFull()
        bad = scan_errors(wb)
        print("formula errors:", len(bad), bad[:10])
        ok &= not bad
        d = wb.Worksheets("Dashboard")

        def funnel():
            xl.Calculate()
            return [int(d.Range(f"C{r}").Value) for r in range(15, 19)]

        cases = [("All teams", "All reps", 1, 12), ("Mid-Market", "All reps", 7, 12),
                 ("All teams", "Vikram Nair", 1, 12), ("Enterprise", "All reps", 4, 9),
                 ("All teams", "Karthik Iyer", 12, 3)]
        for team, rep, w1, w2 in cases:
            d.Range("C6").Value, d.Range("F6").Value = team, rep
            d.Range("I6").Value, d.Range("K6").Value = w1, w2
            got = funnel()
            q = weekly[weekly.week_no.between(min(w1, w2), max(w1, w2))]
            if team != "All teams":
                q = q[q.team == team]
            if rep != "All reps":
                q = q[q.rep_name == rep]
            exp = q[["calls", "connected", "meetings", "opportunities"]].sum().astype(int).tolist()
            status = "OK " if got == exp else "BAD"
            ok &= got == exp
            print(f"{status} {team:10} {rep:13} w{w1}-{w2}: excel={got} pandas={exp}")
        bad = scan_errors(wb)
        ok &= not bad
        print("errors after filter tests:", len(bad))

        # Screenshot 1: a filtered view; screenshot 2: the default view (left saved).
        d.Range("C6").Value, d.Range("F6").Value = "Mid-Market", "All reps"
        d.Range("I6").Value, d.Range("K6").Value = 1, 12
        xl.Calculate()
        IMG.mkdir(exist_ok=True)
        export_range(d, "A1:S22", IMG / "excel_dashboard_midmarket_top.png")
        d.Range("C6").Value = "All teams"
        xl.Calculate()
        export_range(d, "A1:S37", IMG / "excel_dashboard_top.png")
        export_range(d, "A38:S66", IMG / "excel_dashboard_leaderboard.png")
        export_range(wb.Worksheets("Weekly by Rep"), "A1:P30", IMG / "excel_weekly_by_rep.png")
        d.Activate()
        d.Range("C6").Select()
        wb.Save()
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()
    print("ALL CHECKS PASSED" if ok else "CHECKS FAILED")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
