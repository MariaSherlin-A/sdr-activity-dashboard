"""
Build excel/SDR_Activity_Dashboard.xlsx from data/sdr_weekly_summary.csv.

Every number on the Dashboard and Weekly by Rep sheets is a live formula
(SUMIFS over named ranges), so the drop-down filters recalculate it.
All data is MADE-UP practice data; the workbook says so on every sheet.
"""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "excel" / "SDR_Activity_Dashboard.xlsx"

PLUM, PLUM_2, PLUM_3, PLUM_4 = "6A1B5A", "8E3B7E", "B572A6", "D9B3D0"
INK, GREY, LINE, PAPER = "1F1A1E", "6B6B6B", "E7D6E3", "F7F1F6"
WARN_BG, WARN_FG = "FDECEA", "B3261E"
INPUT_BG = "FFF4C2"
FONT = "Arial"

STAGES = [("Calls", "d_calls", "t_calls"), ("Connected", "d_conn", "t_conn"),
          ("Meetings", "d_meet", "t_meet"), ("Opportunities", "d_opp", "t_opp")]
BANNER = ("MADE-UP PRACTICE DATA. The company, the people and every number here are "
          "invented for portfolio practice. Not real sales results.")


def f(size=10, bold=False, color=INK, italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)


thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
BOTTOM = Border(bottom=Side(style="thin", color=PLUM_4))


def banner(ws, row, c1, c2):
    ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    cell = ws.cell(row, c1, BANNER)
    cell.font = f(9, True, WARN_FG)
    cell.fill = fill(WARN_BG)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def header_row(ws, row, c1, labels, widths=None):
    for i, lab in enumerate(labels):
        c = ws.cell(row, c1 + i, lab)
        c.font = f(9, True, "FFFFFF")
        c.fill = fill(PLUM)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def section(ws, row, col, text, sub=None):
    ws.cell(row, col, text).font = f(12, True, PLUM)
    if sub:
        ws.cell(row + 1, col, sub).font = f(9, color=GREY, italic=True)


def name(wb, nm, ref):
    wb.defined_names[nm] = DefinedName(nm, attr_text=ref)


def sumifs(metric, team="sel_team", rep="sel_rep", w1="wk_from", w2="wk_to"):
    """SUMIFS over the Data sheet with the current filters."""
    parts = [metric, "d_team", team, "d_rep", rep]
    if w1 is not None:
        parts += ["d_week", f'">="&{w1}', "d_week", f'"<="&{w2}']
    return "SUMIFS(" + ",".join(parts) + ")"


def main():
    weekly = pd.read_csv(ROOT / "data" / "sdr_weekly_summary.csv")
    reps = pd.read_csv(ROOT / "data" / "sdr_reps.csv")
    weekly = weekly.merge(reps[["rep_id", "target_calls_per_week", "target_connected_per_week",
                                "target_meetings_per_week", "target_opportunities_per_week"]],
                          on="rep_id")
    weekly = weekly.sort_values(["week_no", "team", "rep_id"]).reset_index(drop=True)
    n_rows = len(weekly)
    last = n_rows + 1
    rep_names = reps.rep_name.tolist()
    weeks = sorted(weekly.week_no.unique())
    week_starts = weekly.groupby("week_no").week_start.first()

    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    grid = wb.create_sheet("Weekly by Rep")
    data = wb.create_sheet("Data")
    rsheet = wb.create_sheet("Reps")
    about = wb.create_sheet("About")
    lists = wb.create_sheet("Lists")

    # ------------------------------------------------------------------ Data
    cols = ["week_no", "week_start", "rep_id", "rep_name", "team", "calls", "connected",
            "meetings", "opportunities", "target_calls", "target_connected",
            "target_meetings", "target_opportunities", "data_source"]
    data.append(cols)
    for r in weekly.itertuples(index=False):
        data.append([int(r.week_no), pd.Timestamp(r.week_start).to_pydatetime(), r.rep_id,
                     r.rep_name, r.team, int(r.calls), int(r.connected), int(r.meetings),
                     int(r.opportunities), int(r.target_calls_per_week),
                     int(r.target_connected_per_week), int(r.target_meetings_per_week),
                     int(r.target_opportunities_per_week), "MADE-UP PRACTICE DATA"])
    for row in data.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].number_format = "dd-mmm-yyyy"
    tbl = Table(displayName="tblWeekly", ref=f"A1:N{last}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium12", showRowStripes=True)
    data.add_table(tbl)
    for i, w in enumerate([9, 13, 9, 16, 12, 8, 10, 10, 13, 12, 15, 15, 19, 24], 1):
        data.column_dimensions[get_column_letter(i)].width = w
    data.freeze_panes = "A2"
    for c in data[1]:
        c.font = f(10, True, "FFFFFF")
    for row in data.iter_rows(min_row=2):
        for c in row:
            c.font = f(10)
    data.cell(1, 14).comment = Comment("Every row is invented for practice.", "Maria Sherlin A")

    for nm, col in [("d_week", "A"), ("d_rep", "D"), ("d_team", "E"), ("d_calls", "F"),
                    ("d_conn", "G"), ("d_meet", "H"), ("d_opp", "I"), ("t_calls", "J"),
                    ("t_conn", "K"), ("t_meet", "L"), ("t_opp", "M")]:
        name(wb, nm, f"Data!${col}$2:${col}${last}")

    # ------------------------------------------------------------------ Reps
    rsheet.append(["rep_id", "rep_name", "team", "start_date", "target_calls_per_week",
                   "target_connected_per_week", "target_meetings_per_week",
                   "target_opportunities_per_week", "data_source"])
    for r in reps.itertuples(index=False):
        rsheet.append([r.rep_id, r.rep_name, r.team, pd.Timestamp(r.start_date).to_pydatetime(),
                       r.target_calls_per_week, r.target_connected_per_week,
                       r.target_meetings_per_week, r.target_opportunities_per_week,
                       "MADE-UP PRACTICE DATA"])
    for row in rsheet.iter_rows(min_row=2, min_col=4, max_col=4):
        row[0].number_format = "dd-mmm-yyyy"
    rt = Table(displayName="tblReps", ref=f"A1:I{len(reps) + 1}")
    rt.tableStyleInfo = TableStyleInfo(name="TableStyleMedium12", showRowStripes=True)
    rsheet.add_table(rt)
    for i, w in enumerate([9, 16, 12, 13, 14, 14, 14, 16, 24], 1):
        rsheet.column_dimensions[get_column_letter(i)].width = w
    for row in rsheet.iter_rows():
        for c in row:
            c.font = f(10, c.row == 1, "FFFFFF" if c.row == 1 else INK)
    rsheet.cell(len(reps) + 3, 1, "Targets are weekly, per rep, and made up (in line with "
                "common SDR ratios: ~10% connect, ~15% meeting per connect, ~50% opp per meeting).").font = f(9, color=GREY, italic=True)

    # ------------------------------------------------------------------ Lists (helper, hidden)
    lists["A1"], lists["B1"] = "Helper", "Value"
    lists["A2"], lists["B2"] = "Team criterion", '=IF(Dashboard!$C$6="All teams","*",Dashboard!$C$6)'
    lists["A3"], lists["B3"] = "Rep criterion", '=IF(Dashboard!$F$6="All reps","*",Dashboard!$F$6)'
    lists["A4"], lists["B4"] = "Week from", "=MIN(Dashboard!$I$6,Dashboard!$K$6)"
    lists["A5"], lists["B5"] = "Week to", "=MAX(Dashboard!$I$6,Dashboard!$K$6)"
    name(wb, "sel_team", "Lists!$B$2")
    name(wb, "sel_rep", "Lists!$B$3")
    name(wb, "wk_from", "Lists!$B$4")
    name(wb, "wk_to", "Lists!$B$5")
    lists["D1"] = "Teams"
    for i, t in enumerate(["All teams", "Mid-Market", "Enterprise"], 2):
        lists.cell(i, 4, t)
    lists["E1"] = "Reps"
    for i, r in enumerate(["All reps"] + rep_names, 2):
        lists.cell(i, 5, r)
    lists["F1"] = "Weeks"
    for i, w in enumerate(weeks, 2):
        lists.cell(i, 6, int(w))
    lists["G1"] = "Metrics"
    for i, m in enumerate(["Calls", "Connected", "Meetings", "Opportunities"], 2):
        lists.cell(i, 7, m)
    # Funnel chart helper: an invisible spacer bar centres each stage bar.
    # Real counts shrink ~120x from calls to opps, so bars use stepped widths
    # (stage order) and the real count + conversion are written inside each bar.
    lists["I1"], lists["J1"], lists["K1"] = "Stage label", "Spacer", "Bar width"
    for i, (st, _, _) in enumerate(STAGES):
        r = 2 + i
        conv = "" if i == 0 else f'&CHAR(10)&TEXT(Dashboard!$D${15 + i},"0.0%")'
        lists.cell(r, 9, f'=Dashboard!$B${15 + i}&"  "&TEXT(Dashboard!$C${15 + i},"#,##0"){conv}')
        width = [100, 80, 62, 46][i]
        lists.cell(r, 10, (100 - width) / 2)
        lists.cell(r, 11, width)
    lists.sheet_state = "hidden"

    # ------------------------------------------------------------------ Dashboard
    ws = dash
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    widths = {"A": 2, "B": 18, "C": 13, "D": 13, "E": 13, "F": 15, "G": 13, "H": 13, "I": 11,
              "J": 11, "K": 11, "L": 11, "M": 11, "N": 11, "O": 11, "P": 11, "Q": 2}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    for r in range(1, 75):
        for c in range(1, 18):
            ws.cell(r, c).font = f(10)

    ws["B1"] = "SDR Activity Funnel Dashboard"
    ws["B1"].font = f(20, True, PLUM)
    ws.row_dimensions[1].height = 30
    ws["B2"] = ("Calls > Connected > Meetings > Opportunities, by week and by rep  |  "
                "Q3 2026, 12 weeks, 8 SDRs in 2 teams  |  PracticeCo (fictional)")
    ws["B2"].font = f(10, color=GREY)
    banner(ws, 3, 2, 16)

    # Filters
    ws["B5"] = "FILTERS"
    ws["B5"].font = f(9, True, PLUM)
    labels = {"B6": "Team", "E6": "Rep", "H6": "Week from", "J6": "Week to"}
    for ref, lab in labels.items():
        ws[ref] = lab
        ws[ref].font = f(10, True)
        ws[ref].alignment = Alignment(horizontal="right")
    inputs = {"C6": "All teams", "F6": "All reps", "I6": 1, "K6": 12}
    for ref, val in inputs.items():
        ws[ref] = val
        ws[ref].fill = fill(INPUT_BG)
        ws[ref].border = BOX
        ws[ref].font = f(10, True, "0000FF")
        ws[ref].alignment = Alignment(horizontal="center")
    ws.merge_cells("C6:D6")
    ws.merge_cells("F6:G6")
    ws["D5"] = "Yellow cells are drop-downs: change them and every number below updates."
    ws["D5"].font = f(8, color=GREY, italic=True)
    ws["B7"] = ('=IF(AND(Dashboard!$F$6<>"All reps",Dashboard!$C$6<>"All teams",'
                'COUNTIFS(d_rep,Dashboard!$F$6,d_team,Dashboard!$C$6)=0),'
                '"Note: the selected rep is not in the selected team, so the numbers are zero.","")')
    ws["B7"].font = f(9, True, WARN_FG)

    dv_team = DataValidation(type="list", formula1="=Lists!$D$2:$D$4", allow_blank=False)
    dv_rep = DataValidation(type="list", formula1=f"=Lists!$E$2:$E${2 + len(rep_names)}", allow_blank=False)
    dv_wk = DataValidation(type="list", formula1=f"=Lists!$F$2:$F${1 + len(weeks)}", allow_blank=False)
    for dv, ref in [(dv_team, "C6"), (dv_rep, "F6"), (dv_wk, "I6"), (dv_wk, "K6")]:
        dv.error, dv.errorTitle = "Pick a value from the list.", "Invalid choice"
        ws.add_data_validation(dv)
        dv.add(ref)

    # KPI tiles (row 9-11)
    tiles = [("B", "D", "CALLS", "=C15", '="Weeks "&wk_from&" to "&wk_to'),
             ("E", "F", "CONNECTED", "=C16", '=TEXT(D16,"0.0%")&" of calls"'),
             ("G", "I", "MEETINGS", "=C17", '=TEXT(D17,"0.0%")&" of connects"'),
             ("J", "L", "OPPORTUNITIES", "=C18", '=TEXT(D18,"0.0%")&" of meetings"'),
             ("M", "P", "OPP TARGET ATTAINMENT", "=H18", '=TEXT(C18,"#,##0")&" of "&TEXT(G18,"#,##0")&" target opps"')]
    for c1, c2, lab, val, sub in tiles:
        for r, content, font, h in [(9, lab, f(8, True, GREY), 16), (10, val, f(22, True, PLUM), 34),
                                    (11, sub, f(9, color=GREY), 16)]:
            ws.merge_cells(f"{c1}{r}:{c2}{r}")
            cell = ws[f"{c1}{r}"]
            cell.value = content
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[r].height = h
        for r in (9, 10, 11):
            for col in range(ws[f"{c1}9"].column, ws[f"{c2}9"].column + 1):
                ws.cell(r, col).fill = fill(PAPER)
        ws[f"{c1}10"].number_format = "0.0%" if "ATTAINMENT" in lab else "#,##0"

    # Funnel table (rows 13-18)
    section(ws, 13, 2, "Funnel", None)
    header_row(ws, 14, 2, ["Stage", "Count", "Conversion from previous stage",
                           "Conversion from calls", "Drop-off from previous", "Target",
                           "Attainment"])
    for i, (st, metric, target) in enumerate(STAGES):
        r = 15 + i
        ws.cell(r, 2, st).font = f(10, True)
        ws.cell(r, 3, "=" + sumifs(metric)).number_format = "#,##0"
        if i == 0:
            ws.cell(r, 4, "=IF(C15>0,1,0)")
            ws.cell(r, 6, 0)
        else:
            ws.cell(r, 4, f"=IFERROR(C{r}/C{r - 1},0)")
            ws.cell(r, 6, f"=C{r - 1}-C{r}")
        ws.cell(r, 5, f"=IFERROR(C{r}/$C$15,0)")
        ws.cell(r, 7, "=" + sumifs(target)).number_format = "#,##0"
        ws.cell(r, 8, f"=IFERROR(C{r}/G{r},0)")
        for col, fmt in [(4, "0.0%"), (5, "0.0%"), (6, "#,##0"), (8, "0.0%")]:
            ws.cell(r, col).number_format = fmt
        for col in range(2, 9):
            ws.cell(r, col).border = BOTTOM
            if col > 2:
                ws.cell(r, col).alignment = Alignment(horizontal="center")
    ws.conditional_formatting.add("H15:H18", CellIsRule(operator="greaterThanOrEqual", formula=["1"],
                                                        font=Font(name=FONT, color="2E7D32", bold=True)))
    ws.conditional_formatting.add("H15:H18", CellIsRule(operator="lessThan", formula=["0.85"],
                                                        font=Font(name=FONT, color=WARN_FG, bold=True)))
    ws["B19"] = ("Attainment = actual / sum of weekly targets for the rep-weeks in the filter. "
                 "Green = at or above target, red = under 85%.")
    ws["B20"] = "Funnel chart: bar widths show stage order; labels give real counts and % conversion from the previous stage."
    ws["B20"].font = f(8, color=GREY, italic=True)
    ws["B19"].font = f(8, color=GREY, italic=True)

    # Funnel chart: stacked horizontal bar with invisible spacer
    fc = BarChart()
    fc.type = "bar"
    fc.grouping = "stacked"
    fc.overlap = 100
    fc.gapWidth = 25
    fc.title = "Funnel (made-up data)"
    cats = Reference(lists, min_col=9, min_row=2, max_row=5)
    fc.add_data(Reference(lists, min_col=10, min_row=1, max_row=5), titles_from_data=True)
    fc.add_data(Reference(lists, min_col=11, min_row=1, max_row=5), titles_from_data=True)
    fc.set_categories(cats)
    spacer, count = fc.series
    spacer.graphicalProperties = GraphicalProperties(noFill=True)
    spacer.graphicalProperties.line.noFill = True
    count.graphicalProperties = GraphicalProperties(solidFill=PLUM)
    count.graphicalProperties.line.noFill = True
    count.dLbls = DataLabelList()
    count.dLbls.showCatName = True
    count.dLbls.showSerName = count.dLbls.showVal = count.dLbls.showLegendKey = False
    count.dLbls.position = "ctr"
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
    from openpyxl.drawing.text import RichTextProperties
    count.dLbls.txPr = RichText(bodyPr=RichTextProperties(wrap="none"), p=[Paragraph(pPr=ParagraphProperties(
        defRPr=CharacterProperties(sz=900, b=True, solidFill="FFFFFF")), endParaRPr=CharacterProperties())])
    fc.y_axis.delete = True
    fc.y_axis.majorGridlines = None
    fc.x_axis.delete = True
    fc.x_axis.scaling.orientation = "maxMin"
    fc.y_axis.scaling.min, fc.y_axis.scaling.max = 0, 100
    fc.legend = None
    fc.roundedCorners = False
    fc.title.overlay = False
    fc.width, fc.height = 14.5, 5.6
    ws.add_chart(fc, "J13")

    # Weekly trend (rows 22-35), team + rep filters apply, week range is shaded
    section(ws, 21, 2, "Weekly trend",
            "Team and rep filters apply; weeks outside the chosen range are greyed.")
    header_row(ws, 23, 2, ["Week", "Week starting", "Calls", "Connected", "Meetings",
                           "Opportunities", "Connect rate", "Meeting rate (per connect)",
                           "Opp rate (per meeting)"])
    for i, w in enumerate(weeks):
        r = 24 + i
        ws.cell(r, 2, int(w)).alignment = Alignment(horizontal="center")
        ws.cell(r, 3, pd.Timestamp(week_starts[w]).to_pydatetime()).number_format = "dd-mmm"
        for j, (_, metric, _) in enumerate(STAGES):
            ws.cell(r, 4 + j, "=" + sumifs(metric, w1=f"$B{r}", w2=f"$B{r}")).number_format = "#,##0"
        ws.cell(r, 8, f"=IFERROR(E{r}/D{r},0)")
        ws.cell(r, 9, f"=IFERROR(F{r}/E{r},0)")
        ws.cell(r, 10, f"=IFERROR(G{r}/F{r},0)")
        for col in range(2, 11):
            c = ws.cell(r, col)
            c.border = BOTTOM
            if col >= 8:
                c.number_format = "0.0%"
            if col > 2:
                c.alignment = Alignment(horizontal="center")
    tr = 24 + len(weeks)
    ws.cell(tr, 2, "Total").font = f(10, True)
    for col in range(4, 8):
        L = get_column_letter(col)
        ws.cell(tr, col, f"=SUM({L}24:{L}{tr - 1})").number_format = "#,##0"
    ws.cell(tr, 8, f"=IFERROR(E{tr}/D{tr},0)")
    ws.cell(tr, 9, f"=IFERROR(F{tr}/E{tr},0)")
    ws.cell(tr, 10, f"=IFERROR(G{tr}/F{tr},0)")
    for col in range(2, 11):
        c = ws.cell(tr, col)
        c.font = f(10, True)
        c.fill = fill(PAPER)
        if col >= 8:
            c.number_format = "0.0%"
        if col > 2:
            c.alignment = Alignment(horizontal="center")
    ws.conditional_formatting.add(f"B24:J{tr - 1}", FormulaRule(
        formula=["OR($B24<wk_from,$B24>wk_to)"], font=Font(name=FONT, color="B0B0B0")))
    ws.conditional_formatting.add(f"H24:H{tr - 1}", ColorScaleRule(
        start_type="min", start_color="FFFFFF", end_type="max", end_color=PLUM_4))

    # Meetings + opps columns (one axis; connect rate lives in the table and heatmap)
    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.title = "Meetings and opportunities by week (made-up data)"
    bar.add_data(Reference(ws, min_col=6, max_col=7, min_row=23, max_row=tr - 1), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=2, min_row=24, max_row=tr - 1))
    bar.series[0].graphicalProperties = GraphicalProperties(solidFill=PLUM_3)
    bar.series[1].graphicalProperties = GraphicalProperties(solidFill=PLUM)
    bar.y_axis.majorGridlines = None
    for ax in (bar.x_axis, bar.y_axis):
        ax.delete = False
    bar.legend.position = "b"
    bar.legend.overlay = False
    bar.title.overlay = False
    bar.roundedCorners = False
    bar.width, bar.height = 14.5, 7.6
    ws.add_chart(bar, "L24")

    # Rep leaderboard
    lb0 = tr + 3
    section(ws, lb0, 2, "Rep leaderboard",
            "Week range and team filters apply. The selected rep is highlighted. Rank = opp attainment.")
    header_row(ws, lb0 + 2, 2, ["Rep", "Team", "Calls", "Connected", "Connect rate", "Meetings",
                                "Opportunities", "Opp target", "Opp attainment", "Opps per 100 calls",
                                "Rank"])
    first = lb0 + 3
    for i, r_ in enumerate(reps.itertuples(index=False)):
        r = first + i
        ws.cell(r, 2, r_.rep_name).font = f(10, True)
        ws.cell(r, 3, r_.team)
        team_crit = f'IF(sel_team="*",$C{r},sel_team)'
        ws.cell(r, 4, "=" + sumifs("d_calls", team=team_crit, rep=f"$B{r}"))
        ws.cell(r, 5, "=" + sumifs("d_conn", team=team_crit, rep=f"$B{r}"))
        ws.cell(r, 6, f"=IFERROR(E{r}/D{r},0)")
        ws.cell(r, 7, "=" + sumifs("d_meet", team=team_crit, rep=f"$B{r}"))
        ws.cell(r, 8, "=" + sumifs("d_opp", team=team_crit, rep=f"$B{r}"))
        ws.cell(r, 9, "=" + sumifs("t_opp", team=team_crit, rep=f"$B{r}"))
        ws.cell(r, 10, f"=IFERROR(H{r}/I{r},0)")
        ws.cell(r, 11, f"=IFERROR(H{r}/D{r}*100,0)")
        ws.cell(r, 12, f"=IF(D{r}=0,\"-\",COUNTIFS($D${first}:$D${first + len(reps) - 1},\">0\","
                       f"$J${first}:$J${first + len(reps) - 1},\">\"&J{r})+1)")
        for col, fmt in [(4, "#,##0"), (5, "#,##0"), (6, "0.0%"), (7, "#,##0"), (8, "#,##0"),
                         (9, "#,##0"), (10, "0%"), (11, "0.00")]:
            ws.cell(r, col).number_format = fmt
        for col in range(2, 13):
            ws.cell(r, col).border = BOTTOM
            if col > 3:
                ws.cell(r, col).alignment = Alignment(horizontal="center")
    lbl = first + len(reps) - 1
    ws.conditional_formatting.add(f"D{first}:D{lbl}", DataBarRule(
        start_type="num", start_value=0, end_type="max", color=PLUM_4, showValue=True))
    ws.conditional_formatting.add(f"J{first}:J{lbl}", CellIsRule(
        operator="greaterThanOrEqual", formula=["1"], fill=fill("D5ECD8")))
    ws.conditional_formatting.add(f"J{first}:J{lbl}", CellIsRule(
        operator="lessThan", formula=["0.85"], fill=fill("F6C9CC")))
    ws.conditional_formatting.add(f"B{first}:L{lbl}", FormulaRule(
        formula=[f"$B{first}=Dashboard!$F$6"], font=Font(name=FONT, bold=True, color=PLUM),
        border=Border(left=Side(style="medium", color=PLUM))))

    # Actual vs target chart
    vc = BarChart()
    vc.type = "bar"
    vc.grouping = "clustered"
    vc.title = "Opportunities vs target by rep (made-up data)"
    vc.add_data(Reference(ws, min_col=8, max_col=9, min_row=lb0 + 2, max_row=lbl), titles_from_data=True)
    vc.set_categories(Reference(ws, min_col=2, min_row=first, max_row=lbl))
    vc.series[0].graphicalProperties = GraphicalProperties(solidFill=PLUM)
    vc.series[1].graphicalProperties = GraphicalProperties(solidFill=PLUM_4)
    vc.x_axis.scaling.orientation = "maxMin"
    vc.x_axis.delete = vc.y_axis.delete = False
    vc.y_axis.majorGridlines = None
    vc.legend.position = "b"
    vc.legend.overlay = False
    vc.title.overlay = False
    vc.roundedCorners = False
    vc.width, vc.height = 15.5, 8
    ws.add_chart(vc, f"B{lbl + 3}")

    # Insights (static notes about the full quarter, all made up)
    ins = lbl + 3
    ws.cell(ins, 10, "What the made-up data shows (full quarter, all reps)").font = f(12, True, PLUM)
    notes = [
        "1. Mid-Market connect rate rises from 9.0% (weeks 1-6) to 12.1% (weeks 7-12), after the team's calls "
        "shift to the 4-6 pm block. Test the same block with Enterprise.",
        "2. Divya Raman makes the most dials (4,401) but has the lowest Mid-Market connect rate (8.6%). "
        "Coach on list quality and opening lines rather than on more volume.",
        "3. Vikram Nair books meetings at a normal rate but only 30% become opportunities "
        "(average across all reps: 48%). Review his discovery calls with the AE.",
        "4. Karthik Iyer (new hire, week 3) ramped to full volume by week 7, roughly on plan.",
        "5. Rohan Das has the fewest dials but the best meeting-to-opportunity rate (71%).",
    ]
    for i, n in enumerate(notes):
        ws.merge_cells(start_row=ins + 1 + i * 2, start_column=10, end_row=ins + 2 + i * 2, end_column=16)
        c = ws.cell(ins + 1 + i * 2, 10, n)
        c.font = f(9)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(ins + 12, 10, "These patterns were planted in the generator on purpose so the "
            "dashboard has something to find.").font = f(8, color=GREY, italic=True)
    ws.freeze_panes = "A8"

    # ------------------------------------------------------------------ Weekly by Rep
    g = grid
    g.sheet_view.showGridLines = False
    g.column_dimensions["A"].width = 2
    g.column_dimensions["B"].width = 18
    g.column_dimensions["C"].width = 12
    for c in range(4, 4 + len(weeks) + 1):
        g.column_dimensions[get_column_letter(c)].width = 8
    g["B1"] = "Weekly activity by rep"
    g["B1"].font = f(18, True, PLUM)
    g["B2"] = "Pick a metric to see it for every rep and week. The second grid is always connect rate."
    g["B2"].font = f(10, color=GREY)
    banner(g, 3, 2, 4 + len(weeks))
    g["B5"] = "Metric"
    g["B5"].font = f(10, True)
    g["C5"] = "Meetings"
    g["C5"].fill = fill(INPUT_BG)
    g["C5"].font = f(10, True, "0000FF")
    g["C5"].border = BOX
    dv_m = DataValidation(type="list", formula1="=Lists!$G$2:$G$5", allow_blank=False)
    g.add_data_validation(dv_m)
    dv_m.add("C5")
    metric_expr = 'CHOOSE(MATCH($C$5,Lists!$G$2:$G$5,0),d_calls,d_conn,d_meet,d_opp)'

    def grid_block(top, title, kind):
        g.cell(top, 2, title).font = f(12, True, PLUM)
        header_row(g, top + 1, 2, ["Rep", "Team"] + [f"W{int(w)}" for w in weeks] + ["Total"])
        for i, r_ in enumerate(reps.itertuples(index=False)):
            r = top + 2 + i
            g.cell(r, 2, r_.rep_name).font = f(10, True)
            g.cell(r, 3, r_.team).font = f(10)
            for j, w in enumerate(weeks):
                col = 4 + j
                if kind == "metric":
                    fml = (f'=IF(SUMIFS(d_calls,d_rep,$B{r},d_week,{int(w)})=0,"",'
                           f'SUMIFS({metric_expr},d_rep,$B{r},d_week,{int(w)}))')
                else:
                    fml = (f'=IFERROR(SUMIFS(d_conn,d_rep,$B{r},d_week,{int(w)})/'
                           f'SUMIFS(d_calls,d_rep,$B{r},d_week,{int(w)}),"")')
                c = g.cell(r, col, fml)
                c.number_format = "#,##0" if kind == "metric" else "0.0%"
                c.alignment = Alignment(horizontal="center")
                c.font = f(9)
            tc = 4 + len(weeks)
            if kind == "metric":
                g.cell(r, tc, f"=SUM(D{r}:{get_column_letter(tc - 1)}{r})").number_format = "#,##0"
            else:
                g.cell(r, tc, f"=IFERROR(SUMIFS(d_conn,d_rep,$B{r})/SUMIFS(d_calls,d_rep,$B{r}),\"\")").number_format = "0.0%"
            g.cell(r, tc).font = f(10, True)
            g.cell(r, tc).alignment = Alignment(horizontal="center")
        rng = f"D{top + 2}:{get_column_letter(3 + len(weeks))}{top + 1 + len(reps)}"
        g.conditional_formatting.add(rng, ColorScaleRule(
            start_type="min", start_color="FFFFFF", mid_type="percentile", mid_value=50,
            mid_color=PLUM_4, end_type="max", end_color=PLUM_2))
        return top + 2 + len(reps)

    end = grid_block(7, "Selected metric by rep and week", "metric")
    end = grid_block(end + 2, "Connect rate by rep and week (Mid-Market improves from W7)", "rate")
    g.cell(end + 1, 2, "Blank cell = no calls that week (not yet hired, or on leave).").font = f(8, color=GREY, italic=True)
    g.freeze_panes = "D7"

    # ------------------------------------------------------------------ About
    a = about
    a.sheet_view.showGridLines = False
    a.column_dimensions["A"].width = 2
    a.column_dimensions["B"].width = 26
    a.column_dimensions["C"].width = 100
    a["B1"] = "About this workbook"
    a["B1"].font = f(18, True, PLUM)
    banner(a, 3, 2, 3)
    rows = [
        ("What it is", "A sales-development (SDR) activity funnel: Calls > Connected > Meetings > "
         "Opportunities, by week and by rep, with weekly targets and attainment."),
        ("Data", "MADE UP. Generated by scripts/generate_data.py (fixed seed 2026): 23,998 dials by "
         "8 fictional SDRs at a fictional company, PracticeCo, across 12 weeks (6 Jul to 25 Sep 2026). "
         "This sheet uses the rep x week roll-up; the Power BI report uses the call-level log."),
        ("Calls", "Every outbound dial logged."),
        ("Connected", "The dial reached a live person and a conversation happened."),
        ("Meetings", "A discovery meeting was booked from that conversation."),
        ("Opportunities", "The meeting was accepted by an Account Executive as a sales opportunity. "
         "Credited to the week of the original call (cohort view)."),
        ("Connect rate", "Connected / Calls.  Meeting rate = Meetings / Connected.  "
         "Opp rate = Opportunities / Meetings."),
        ("Targets", "Weekly per rep (made up). Mid-Market: 300 calls, 30 connects, 5 meetings, 3 opps. "
         "Enterprise: 220 calls, 19 connects, 4 meetings, 2 opps. Attainment uses only the weeks a rep "
         "was active (new hire from week 3, one rep on leave in week 7)."),
        ("How to use", "Dashboard: change the yellow drop-downs (team, rep, week range). Weekly by Rep: "
         "pick a metric for the heatmap. Data and Reps hold the inputs as Excel tables."),
        ("Built with", "Python (pandas, openpyxl) for the data and workbook; all figures are live "
         "SUMIFS formulas over named ranges (d_calls, d_conn, sel_team, wk_from ...)."),
        ("Author", "Maria Sherlin A, practice project for SDR and Sales Operations roles."),
    ]
    for i, (k, v) in enumerate(rows):
        r = 5 + i
        a.cell(r, 2, k).font = f(10, True, PLUM)
        c = a.cell(r, 3, v)
        c.font = f(10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        a.cell(r, 2).alignment = Alignment(vertical="top")
        a.row_dimensions[r].height = 30 if len(v) > 100 else 18

    for s in (dash, grid, data, rsheet, about):
        s.sheet_properties.tabColor = PLUM if s is dash else PLUM_4
    dash.print_options.horizontalCentered = True
    dash.page_setup.orientation = "landscape"
    dash.page_setup.fitToWidth = 1
    dash.sheet_properties.pageSetUpPr.fitToPage = True
    wb.active = 0
    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print("saved", OUT)


if __name__ == "__main__":
    main()
