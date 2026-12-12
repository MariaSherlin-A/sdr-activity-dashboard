"""
Generate MADE-UP practice data for the SDR Activity Dashboard.

Nothing in this file is real. The company, the people and every number are
invented with a random-number generator so that a funnel dashboard can be
built and practised on. The seed is fixed, so the output is the same each run.

Outputs (in data/):
  sdr_reps.csv            one row per (fictional) SDR: team, start date, weekly targets
  sdr_activity_log.csv    one row per dial: date, rep, and how far down the funnel it went
  sdr_daily_summary.csv   the log rolled up to rep x day (used by the Excel workbook)
  sdr_weekly_summary.csv  the log rolled up to rep x week (Excel workbook and web dashboard)
  sdr_weeks.csv           week dimension (Power BI)
  sdr_rep_week_targets.csv  weekly targets for each rep-week with activity (Power BI)

Funnel stages, each a subset of the one before:
  Call -> Connected (a live conversation) -> Meeting (booked)
       -> Opportunity (meeting accepted by an Account Executive)
An opportunity is credited to the week of the call that started it (cohort view).
"""

from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

SEED = 2026
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data"

QUARTER_START = date(2026, 7, 6)   # Monday, week 1
WEEKS = 12
PTO_DAYS = {"SDR-04": [date(2026, 8, 17) + timedelta(d) for d in range(5)]}  # a week off
HOLIDAYS = {date(2026, 8, 15)}  # a Saturday anyway; kept to show the idea

# Fictional reps. "profile" sets the shape of each person's numbers so the
# dashboard has stories to find (all planted on purpose, all made up).
REPS = [
    # id,      name,             team,          start,              calls/day, connect, meet|conn, opp|meet
    ("SDR-01", "Aarav Menon",    "Mid-Market",  date(2025, 11, 3),  62, 0.105, 0.17, 0.52),  # steady top performer
    ("SDR-02", "Divya Raman",    "Mid-Market",  date(2026, 2, 2),   78, 0.082, 0.12, 0.45),  # most dials, weaker conversion
    ("SDR-03", "Karthik Iyer",   "Mid-Market",  date(2026, 7, 20),  58, 0.095, 0.15, 0.50),  # new hire, ramps from week 3
    ("SDR-04", "Meera Pillai",   "Mid-Market",  date(2025, 6, 9),   60, 0.110, 0.16, 0.55),  # one week of leave in week 7
    ("SDR-05", "Rohan Das",      "Enterprise",  date(2025, 9, 15),  44, 0.090, 0.20, 0.62),  # few dials, best meeting->opp
    ("SDR-06", "Sneha Kapoor",   "Enterprise",  date(2026, 1, 12),  48, 0.085, 0.18, 0.58),
    ("SDR-07", "Vikram Nair",    "Enterprise",  date(2025, 4, 21),  46, 0.080, 0.14, 0.40),  # meetings fine, opps lag: coaching case
    ("SDR-08", "Ananya Rao",     "Enterprise",  date(2026, 3, 2),   50, 0.088, 0.19, 0.60),
]

# Weekly targets per rep, by team (made up, in line with common SDR ratios).
TARGETS = {
    "Mid-Market": {"calls": 300, "connected": 30, "meetings": 5, "opportunities": 3},
    "Enterprise": {"calls": 220, "connected": 19, "meetings": 4, "opportunities": 2},
}


def workdays():
    days = []
    for w in range(WEEKS):
        monday = QUARTER_START + timedelta(weeks=w)
        for d in range(5):
            day = monday + timedelta(days=d)
            if day not in HOLIDAYS:
                days.append((w + 1, monday, day))
    return days


def main():
    rng = np.random.default_rng(SEED)
    OUT.mkdir(exist_ok=True)

    rows = []
    for rep_id, name, team, start, calls_day, p_conn, p_meet, p_opp in REPS:
        for week, monday, day in workdays():
            if day < start or day in PTO_DAYS.get(rep_id, []):
                continue
            # New hire ramp: 55% of normal volume in week 1 on the job, full by week 5.
            weeks_in = (day - start).days // 7
            ramp = min(1.0, 0.55 + 0.11 * weeks_in) if start >= QUARTER_START else 1.0
            # Planted pattern: from week 7 Mid-Market moves its calling block to
            # 4-6 pm, and its connect rate goes up by about a quarter.
            conn = p_conn * (1.25 if team == "Mid-Market" and week >= 7 else 1.0)
            # Friday dip in volume.
            vol = calls_day * ramp * (0.8 if day.weekday() == 4 else 1.0)
            n_calls = max(0, int(rng.normal(vol, vol * 0.12)))
            for _ in range(n_calls):
                late_block = team == "Mid-Market" and week >= 7
                hour_p = ([.07, .09, .09, .05, .10, .12, .26, .22] if late_block
                          else [.12, .16, .15, .07, .13, .14, .13, .10])
                hour = int(rng.choice([9, 10, 11, 12, 14, 15, 16, 17], p=hour_p))
                c = rng.random() < conn * ramp ** 0.5
                m = c and rng.random() < p_meet
                o = m and rng.random() < p_opp
                rows.append((day, week, monday, hour, rep_id, int(c), int(m), int(o)))

    log = pd.DataFrame(rows, columns=["call_date", "week_no", "week_start", "call_hour",
                                      "rep_id", "connected", "meeting", "opportunity"])
    log = log.sort_values(["call_date", "rep_id", "call_hour"], kind="stable").reset_index(drop=True)
    log.insert(0, "activity_id", [f"ACT-{i:06d}" for i in range(1, len(log) + 1)])
    log["outcome"] = np.select(
        [log.opportunity == 1, log.meeting == 1, log.connected == 1],
        ["Opportunity", "Meeting booked", "Connected - no meeting"], "No connect")
    log["data_source"] = "MADE-UP PRACTICE DATA"

    reps = pd.DataFrame(REPS, columns=["rep_id", "rep_name", "team", "start_date",
                                       "_c", "_p1", "_p2", "_p3"]).drop(columns=["_c", "_p1", "_p2", "_p3"])
    for k in ["calls", "connected", "meetings", "opportunities"]:
        reps[f"target_{k}_per_week"] = reps.team.map(lambda t: TARGETS[t][k])
    reps["data_source"] = "MADE-UP PRACTICE DATA"

    agg = {"calls": ("activity_id", "count"), "connected": ("connected", "sum"),
           "meetings": ("meeting", "sum"), "opportunities": ("opportunity", "sum")}
    daily = log.groupby(["call_date", "week_no", "week_start", "rep_id"], as_index=False).agg(**agg)
    daily = daily.merge(reps[["rep_id", "rep_name", "team"]], on="rep_id")
    daily = daily[["call_date", "week_no", "week_start", "rep_id", "rep_name", "team",
                   "calls", "connected", "meetings", "opportunities"]]
    weekly = daily.groupby(["week_no", "week_start", "rep_id", "rep_name", "team"],
                           as_index=False)[["calls", "connected", "meetings", "opportunities"]].sum()

    # Dimension + target tables for the Power BI star schema.
    weeks = (log[["week_no", "week_start"]].drop_duplicates().sort_values("week_no")
             .assign(week_label=lambda d: "W" + d.week_no.astype(str).str.zfill(2) + " "
                     + pd.to_datetime(d.week_start).dt.strftime("%d %b"),
                     week_short=lambda d: "W" + d.week_no.astype(str).str.zfill(2)))
    targets = weekly[["rep_id", "week_no"]].merge(reps, on="rep_id")
    targets = targets[["rep_id", "week_no", "target_calls_per_week", "target_connected_per_week",
                       "target_meetings_per_week", "target_opportunities_per_week"]]
    targets.columns = ["rep_id", "week_no", "target_calls", "target_connected",
                       "target_meetings", "target_opportunities"]
    weeks.to_csv(OUT / "sdr_weeks.csv", index=False)
    targets.to_csv(OUT / "sdr_rep_week_targets.csv", index=False)

    log.to_csv(OUT / "sdr_activity_log.csv", index=False)
    reps.to_csv(OUT / "sdr_reps.csv", index=False)
    daily.to_csv(OUT / "sdr_daily_summary.csv", index=False)
    weekly.to_csv(OUT / "sdr_weekly_summary.csv", index=False)

    t = log[["connected", "meeting", "opportunity"]].sum()
    print(f"MADE-UP data written: {len(log):,} calls, {t.connected:,} connected, "
          f"{t.meeting:,} meetings, {t.opportunity:,} opportunities")
    print(weekly.groupby("rep_name")[["calls", "connected", "meetings", "opportunities"]].sum())


if __name__ == "__main__":
    main()
