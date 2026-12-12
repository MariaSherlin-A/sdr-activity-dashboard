"""
Build docs/index.html (the GitHub Pages version) from the made-up data.

The page embeds a compact cube, one row per rep x week x call hour:
[rep_index, week_no, hour, calls, connected, meetings, opportunities],
so every filter is computed in the browser with no server.
"""

import json
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]


def main():
    log = pd.read_csv(ROOT / "data" / "sdr_activity_log.csv")
    reps = pd.read_csv(ROOT / "data" / "sdr_reps.csv")
    weeks = pd.read_csv(ROOT / "data" / "sdr_weeks.csv")
    targets = pd.read_csv(ROOT / "data" / "sdr_rep_week_targets.csv")
    idx = {r: i for i, r in enumerate(reps.rep_id)}

    cube = (log.groupby(["rep_id", "week_no", "call_hour"])
            .agg(calls=("activity_id", "count"), conn=("connected", "sum"),
                 meet=("meeting", "sum"), opp=("opportunity", "sum")).reset_index())
    data = {
        "note": "MADE-UP PRACTICE DATA",
        "reps": [{"id": r.rep_id, "name": r.rep_name, "team": r.team} for r in reps.itertuples()],
        "weeks": [{"no": int(w.week_no), "label": w.week_label} for w in weeks.itertuples()],
        "cube": [[idx[c.rep_id], int(c.week_no), int(c.call_hour), int(c.calls), int(c.conn),
                  int(c.meet), int(c.opp)] for c in cube.itertuples()],
        "targets": [[idx[t.rep_id], int(t.week_no), int(t.target_opportunities)] for t in targets.itertuples()],
    }
    html = (ROOT / "scripts" / "web_template.html").read_text(encoding="utf-8")
    html = html.replace("/*__DATA__*/null", json.dumps(data, separators=(",", ":")))
    out = ROOT / "docs" / "index.html"
    out.parent.mkdir(exist_ok=True)
    out.write_text(html, encoding="utf-8", newline="\n")
    print(f"wrote {out} ({out.stat().st_size / 1024:.0f} KB, {len(data['cube'])} cube rows)")


if __name__ == "__main__":
    main()
