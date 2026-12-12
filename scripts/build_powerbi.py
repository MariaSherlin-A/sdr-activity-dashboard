"""
Generate the Power BI project (PBIP, PBIR + TMDL) for the SDR Activity Dashboard.

Model (star schema, all MADE-UP practice data):
  Activity  (fact, one row per dial)      -> Reps, Weeks
  Targets   (fact, one row per rep-week)  -> Reps, Weeks
  'Funnel Stage' (disconnected, drives the funnel visual)
  Measures are in a dedicated _Measures table.

Open powerbi/SDR_Activity_Dashboard.pbip in Power BI Desktop and press Refresh.
The CSV folder is a parameter (DataFolder); change it under Transform data >
Edit parameters if the repo lives somewhere else.
"""

import json
import shutil
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PBI = ROOT / "powerbi"
NAME = "SDR_Activity_Dashboard"
SM = PBI / f"{NAME}.SemanticModel"
RP = PBI / f"{NAME}.Report"
DATA_FOLDER = str(ROOT / "data") + "\\"

PLUM, PLUM_3, PLUM_4, GREY, LINE, BG = "#6A1B5A", "#B572A6", "#D9B3D0", "#6B6B6B", "#E7D6E3", "#F7F1F6"
CORAL, WARN = "#E07A5F", "#B3261E"
SERIES_1, SERIES_2 = "#8E3B7E", "#D2603F"  # validated categorical pair (CVD-safe, 3:1 contrast)


def tag(*parts):
    return str(uuid.uuid5(uuid.NAMESPACE_URL, "sdr-dashboard/" + "/".join(parts)))


def write(path: Path, text: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8", newline="\n")


def wjson(path: Path, obj):
    write(path, json.dumps(obj, indent=2, ensure_ascii=True))


# --------------------------------------------------------------------------- semantic model
def column(table, name, dtype, src, fmt=None, summarize="none", sort_by=None, extra=""):
    q = f"'{name}'" if (" " in name or "-" in name) else name
    lines = [f"\tcolumn {q}", f"\t\tdataType: {dtype}"]
    if fmt:
        lines.append(f"\t\tformatString: {fmt}")
    lines += [f"\t\tlineageTag: {tag(table, name)}", f"\t\tsummarizeBy: {summarize}",
              f"\t\tsourceColumn: {src}"]
    if sort_by:
        lines.append(f"\t\tsortByColumn: {sort_by}")
    if extra:
        lines.append(extra)
    return "\n".join(lines) + "\n\n\t\tannotation SummarizationSetBy = Automatic\n"


def csv_partition(table, file, ncols, types):
    t = ", ".join(f'{{"{c}", {ty}}}' for c, ty in types)
    return f"""\tpartition {table} = m
\t\tmode: import
\t\tsource =
\t\t\t\tlet
\t\t\t\t    Source = Csv.Document(File.Contents(DataFolder & "{file}"),[Delimiter=",", Columns={ncols}, Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
\t\t\t\t    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
\t\t\t\t    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{{t}}}, "en-US")
\t\t\t\tin
\t\t\t\t    #"Changed Type"

\tannotation PBI_ResultType = Table
"""


def table(name, cols, partition, hidden=False):
    q = f"'{name}'" if " " in name else name
    head = f"table {q}\n\tlineageTag: {tag(name)}\n"
    if hidden:
        head += "\tisHidden\n"
    return head + "\n" + "\n".join(cols) + "\n" + partition


MEASURES = [
    # name, expression, format, folder
    ("Calls", "COUNTROWS ( Activity )", "#,0", "1 Funnel"),
    ("Connected", "SUM ( Activity[connected] )", "#,0", "1 Funnel"),
    ("Meetings", "SUM ( Activity[meeting] )", "#,0", "1 Funnel"),
    ("Opportunities", "SUM ( Activity[opportunity] )", "#,0", "1 Funnel"),
    ("Connect Rate", "DIVIDE ( [Connected], [Calls] )", "0.0%;-0.0%;0.0%", "2 Conversion"),
    ("Meeting Rate", "DIVIDE ( [Meetings], [Connected] )", "0.0%;-0.0%;0.0%", "2 Conversion"),
    ("Opp Rate", "DIVIDE ( [Opportunities], [Meetings] )", "0.0%;-0.0%;0.0%", "2 Conversion"),
    ("Call to Opp Rate", "DIVIDE ( [Opportunities], [Calls] )", "0.00%;-0.00%;0.00%", "2 Conversion"),
    ("Opps per 100 Calls", "DIVIDE ( [Opportunities] * 100, [Calls] )", "0.00", "2 Conversion"),
    ("Call Target", "SUM ( Targets[target_calls] )", "#,0", "3 Targets"),
    ("Meeting Target", "SUM ( Targets[target_meetings] )", "#,0", "3 Targets"),
    ("Opp Target", "SUM ( Targets[target_opportunities] )", "#,0", "3 Targets"),
    ("Call Attainment", "DIVIDE ( [Calls], [Call Target] )", "0%;-0%;0%", "3 Targets"),
    ("Meeting Attainment", "DIVIDE ( [Meetings], [Meeting Target] )", "0%;-0%;0%", "3 Targets"),
    ("Opp Attainment", "DIVIDE ( [Opportunities], [Opp Target] )", "0.0%;-0.0%;0.0%", "3 Targets"),
    ("Attainment Background",
     'SWITCH ( TRUE (), ISBLANK ( [Opp Attainment] ), BLANK (), [Opp Attainment] >= 1, "#D5ECD8", '
     '[Opp Attainment] < 0.85, "#F6C9CC", "#FFFFFF" )', None, "3 Targets"),
    ("Active Reps", "DISTINCTCOUNT ( Activity[rep_id] )", "0", "4 Team"),
    ("Calls per Rep per Week",
     "DIVIDE ( [Calls], COUNTROWS ( SUMMARIZE ( Activity, Activity[rep_id], Activity[week_no] ) ) )",
     "#,0", "4 Team"),
    ("Opps Prev Week",
     "VAR w = MAX ( Weeks[week_no] ) RETURN CALCULATE ( [Opportunities], REMOVEFILTERS ( Weeks ), Weeks[week_no] = w - 1 )",
     "#,0", "4 Team"),
    ("Stage Count",
     "SWITCH ( SELECTEDVALUE ( 'Funnel Stage'[Stage] ), \"Calls\", [Calls], \"Connected\", [Connected], "
     "\"Meetings\", [Meetings], \"Opportunities\", [Opportunities] )", "#,0", "1 Funnel"),
    ("Stage Conversion",
     "SWITCH ( SELECTEDVALUE ( 'Funnel Stage'[Stage] ), \"Calls\", 1, \"Connected\", [Connect Rate], "
     "\"Meetings\", [Meeting Rate], \"Opportunities\", [Opp Rate] )", "0.0%;-0.0%;0.0%", "1 Funnel"),
    ("Data Label", "\"MADE-UP PRACTICE DATA - fictional company, people and numbers\"", None, "5 Labels"),
    ("Selection Title",
     "VAR t = IF ( ISFILTERED ( Reps[team] ), CONCATENATEX ( VALUES ( Reps[team] ), Reps[team], \", \" ), \"All teams\" ) "
     "VAR r = IF ( ISFILTERED ( Reps[rep_name] ), CONCATENATEX ( VALUES ( Reps[rep_name] ), Reps[rep_name], \", \" ), \"all reps\" ) "
     "VAR w = \"weeks \" & MIN ( Activity[week_no] ) & \"-\" & MAX ( Activity[week_no] ) "
     "RETURN t & \" | \" & r & \" | \" & w", None, "5 Labels"),
]


def measures_table():
    out = [f"table _Measures\n\tlineageTag: {tag('_Measures')}\n"]
    for name, expr, fmt, folder in MEASURES:
        q = f"'{name}'" if not name.isidentifier() else name
        out.append(f"\tmeasure {q} = {expr}")
        if fmt:
            out.append(f"\t\tformatString: {fmt}")
        out.append(f"\t\tdisplayFolder: {folder}")
        out.append(f"\t\tlineageTag: {tag('m', name)}\n")
    out.append(f"\tcolumn Value\n\t\tdataType: string\n\t\tisHidden\n\t\tlineageTag: {tag('_Measures', 'Value')}"
               "\n\t\tsummarizeBy: none\n\t\tsourceColumn: [Value]\n")
    out.append("\tpartition _Measures = calculated\n\t\tmode: import\n\t\tsource = ROW ( \"Value\", BLANK () )\n")
    return "\n".join(out)


def build_model():
    d = SM / "definition"
    write(SM / "definition.pbism", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
        "version": "4.2", "settings": {}}, indent=2))
    wjson(SM / ".platform", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "SemanticModel", "displayName": NAME},
        "config": {"version": "2.0", "logicalId": tag("sm-logical")}})
    write(d / "database.tmdl", "database\n\tcompatibilityLevel: 1606\n\n")
    write(d / "model.tmdl", f"""model Model
\tculture: en-US
\tdefaultPowerBIDataSourceVersion: powerBI_V3
\tsourceQueryCulture: en-US
\tdataAccessOptions
\t\tlegacyRedirects
\t\treturnErrorValuesAsNull

annotation __PBI_TimeIntelligenceEnabled = 0

annotation PBI_QueryOrder = ["DataFolder","Activity","Reps","Weeks","Targets"]

annotation PBI_ProTooling = ["DevMode"]

ref table Activity
ref table Reps
ref table Weeks
ref table Targets
ref table 'Funnel Stage'
ref table _Measures
""")
    write(d / "expressions.tmdl", f"""expression DataFolder = "{DATA_FOLDER}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
\tlineageTag: {tag('DataFolder')}

\tannotation PBI_ResultType = Text
""")
    rels = [("Activity", "rep_id", "Reps", "rep_id"), ("Activity", "week_no", "Weeks", "week_no"),
            ("Targets", "rep_id", "Reps", "rep_id"), ("Targets", "week_no", "Weeks", "week_no")]
    write(d / "relationships.tmdl", "\n".join(
        f"relationship {tag('rel', a, b, c)}\n\tfromColumn: {a}.{b}\n\ttoColumn: {c}.{e}\n"
        for a, b, c, e in rels))

    T = "Activity"
    write(d / "tables" / "Activity.tmdl", table(T, [
        column(T, "activity_id", "string", "activity_id"),
        column(T, "call_date", "dateTime", "call_date", "dd mmm yyyy"),
        column(T, "week_no", "int64", "week_no", "0", extra="\t\tisHidden"),
        column(T, "week_start", "dateTime", "week_start", "dd mmm yyyy", extra="\t\tisHidden"),
        column(T, "call_hour", "int64", "call_hour", "0"),
        column(T, "rep_id", "string", "rep_id", extra="\t\tisHidden"),
        column(T, "connected", "int64", "connected", "0", "sum"),
        column(T, "meeting", "int64", "meeting", "0", "sum"),
        column(T, "opportunity", "int64", "opportunity", "0", "sum"),
        column(T, "outcome", "string", "outcome"),
        column(T, "data_source", "string", "data_source"),
    ], csv_partition(T, "sdr_activity_log.csv", 11, [
        ("activity_id", "type text"), ("call_date", "type date"), ("week_no", "Int64.Type"),
        ("week_start", "type date"), ("call_hour", "Int64.Type"), ("rep_id", "type text"),
        ("connected", "Int64.Type"), ("meeting", "Int64.Type"), ("opportunity", "Int64.Type"),
        ("outcome", "type text"), ("data_source", "type text")])))

    T = "Reps"
    write(d / "tables" / "Reps.tmdl", table(T, [
        column(T, "rep_id", "string", "rep_id"),
        column(T, "rep_name", "string", "rep_name"),
        column(T, "team", "string", "team"),
        column(T, "start_date", "dateTime", "start_date", "dd mmm yyyy"),
        column(T, "target_calls_per_week", "int64", "target_calls_per_week", "0"),
        column(T, "target_connected_per_week", "int64", "target_connected_per_week", "0"),
        column(T, "target_meetings_per_week", "int64", "target_meetings_per_week", "0"),
        column(T, "target_opportunities_per_week", "int64", "target_opportunities_per_week", "0"),
        column(T, "data_source", "string", "data_source"),
    ], csv_partition(T, "sdr_reps.csv", 9, [
        ("rep_id", "type text"), ("rep_name", "type text"), ("team", "type text"),
        ("start_date", "type date"), ("target_calls_per_week", "Int64.Type"),
        ("target_connected_per_week", "Int64.Type"), ("target_meetings_per_week", "Int64.Type"),
        ("target_opportunities_per_week", "Int64.Type"), ("data_source", "type text")])))

    T = "Weeks"
    write(d / "tables" / "Weeks.tmdl", table(T, [
        column(T, "week_no", "int64", "week_no", "0"),
        column(T, "week_start", "dateTime", "week_start", "dd mmm"),
        column(T, "week_label", "string", "week_label", sort_by="week_no"),
        column(T, "week_short", "string", "week_short", sort_by="week_no"),
    ], csv_partition(T, "sdr_weeks.csv", 4, [
        ("week_no", "Int64.Type"), ("week_start", "type date"), ("week_label", "type text"),
        ("week_short", "type text")])))

    T = "Targets"
    write(d / "tables" / "Targets.tmdl", table(T, [
        column(T, "rep_id", "string", "rep_id", extra="\t\tisHidden"),
        column(T, "week_no", "int64", "week_no", "0", extra="\t\tisHidden"),
        column(T, "target_calls", "int64", "target_calls", "0", "sum"),
        column(T, "target_connected", "int64", "target_connected", "0", "sum"),
        column(T, "target_meetings", "int64", "target_meetings", "0", "sum"),
        column(T, "target_opportunities", "int64", "target_opportunities", "0", "sum"),
    ], csv_partition(T, "sdr_rep_week_targets.csv", 6, [
        ("rep_id", "type text"), ("week_no", "Int64.Type"), ("target_calls", "Int64.Type"),
        ("target_connected", "Int64.Type"), ("target_meetings", "Int64.Type"),
        ("target_opportunities", "Int64.Type")])))

    T = "Funnel Stage"
    write(d / "tables" / "Funnel Stage.tmdl", f"""table 'Funnel Stage'
\tlineageTag: {tag(T)}

\tcolumn Stage
\t\tdataType: string
\t\tlineageTag: {tag(T, 'Stage')}
\t\tsummarizeBy: none
\t\tsourceColumn: [Stage]
\t\tsortByColumn: 'Stage Order'

\tcolumn 'Stage Order'
\t\tdataType: int64
\t\tisHidden
\t\tformatString: 0
\t\tlineageTag: {tag(T, 'Stage Order')}
\t\tsummarizeBy: none
\t\tsourceColumn: [Stage Order]

\tpartition 'Funnel Stage' = calculated
\t\tmode: import
\t\tsource = DATATABLE ( "Stage", STRING, "Stage Order", INTEGER, {{ {{ "Calls", 1 }}, {{ "Connected", 2 }}, {{ "Meetings", 3 }}, {{ "Opportunities", 4 }} }} )
""")
    write(d / "tables" / "_Measures.tmdl", measures_table())


# --------------------------------------------------------------------------- report helpers
def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


def color(c):
    return {"solid": {"color": lit(f"'{c}'")}}


def container(title=None, bg=True):
    obj = {
        "background": [{"properties": {"show": lit("true" if bg else "false"), "color": color("#FFFFFF"),
                                       "transparency": lit("0D")}}],
        "border": [{"properties": {"show": lit("true" if bg else "false"), "color": color(LINE),
                                   "radius": lit("10D")}}],
        "dropShadow": [{"properties": {"show": lit("false")}}],
    }
    if title:
        obj["title"] = [{"properties": {"show": lit("true"), "text": lit(f"'{title}'"),
                                        "fontSize": lit("12D"), "fontColor": color(PLUM),
                                        "bold": lit("true")}}]
    else:
        obj["title"] = [{"properties": {"show": lit("false")}}]
    return obj


def col(entity, prop):
    return {"field": {"Column": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}},
            "queryRef": f"{entity}.{prop}", "nativeQueryRef": prop, "active": True}


def mea(prop, entity="_Measures"):
    return {"field": {"Measure": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}},
            "queryRef": f"{entity}.{prop}", "nativeQueryRef": prop}


def sort_by(field, direction="Ascending"):
    f = field["field"]
    return {"sort": [{"field": f, "direction": direction}], "isDefaultSort": True}


class Page:
    def __init__(self, name, display):
        self.name, self.display, self.visuals = name, display, []

    def add(self, vtype, x, y, w, h, query=None, objects=None, cont=None, sort=None, raw_visual=None):
        n = len(self.visuals) + 1
        z = n * 1000
        visual = raw_visual or {"visualType": vtype}
        if query is not None:
            visual["query"] = {"queryState": {k: {"projections": v} for k, v in query.items()}}
            if sort:
                visual["query"]["sortDefinition"] = sort
        if objects:
            visual["objects"] = objects
        visual["visualContainerObjects"] = cont if cont is not None else container()
        visual["drillFilterOtherVisuals"] = True
        self.visuals.append({
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.15.0/schema.json",
            "name": f"{self.name}_v{n:02d}",
            "position": {"x": x, "y": y, "z": z, "width": w, "height": h, "tabOrder": z},
            "visual": visual})

    # ---- visual shortcuts
    def text(self, x, y, w, h, runs_by_para):
        paras = [{"textRuns": [{"value": t, "textStyle": s} for t, s in runs]} for runs in runs_by_para]
        self.add("textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": paras}}]},
                 cont=container(bg=False))

    def banner(self, x, y, w, h):
        self.add("textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": [{"textRuns": [{
            "value": "MADE-UP PRACTICE DATA. The company (PracticeCo), the 8 SDRs and every number are invented "
                     "for portfolio practice. Not real sales results.",
            "textStyle": {"fontWeight": "bold", "fontSize": "9pt", "color": WARN}}]}]}}]},
            cont={"background": [{"properties": {"show": lit("true"), "color": color("#FDECEA"),
                                                 "transparency": lit("0D")}}],
                  "border": [{"properties": {"show": lit("false")}}],
                  "title": [{"properties": {"show": lit("false")}}],
                  "dropShadow": [{"properties": {"show": lit("false")}}]})

    def slicer(self, x, y, w, h, entity, prop, label, mode="Dropdown"):
        self.add("slicer", x, y, w, h, query={"Values": [col(entity, prop)]}, objects={
            "data": [{"properties": {"mode": lit(f"'{mode}'")}}],
            "header": [{"properties": {"show": lit("true"), "text": lit(f"'{label}'"),
                                       "fontColor": color(PLUM), "textSize": lit("9D")}}],
            "selection": [{"properties": {"singleSelect": lit("false"),
                                          "selectAllCheckboxEnabled": lit("true")}}]})

    def card(self, x, y, w, h, measure):
        self.add("card", x, y, w, h, query={"Values": [mea(measure)]}, objects={
            "labels": [{"properties": {"fontSize": lit("24D"), "color": color(PLUM),
                                       "labelDisplayUnits": lit("1D")}}],
            "categoryLabels": [{"properties": {"show": lit("true"), "fontSize": lit("10D"),
                                               "color": color(GREY)}}]})


def axis_off_titles():
    return {"categoryAxis": [{"properties": {"showAxisTitle": lit("false")}}],
            "valueAxis": [{"properties": {"showAxisTitle": lit("false")}}]}


def build_pages():
    pages = []

    # ---------------- Page 1: Funnel overview
    p = Page("FunnelOverview", "Funnel Overview")
    p.text(16, 2, 660, 64, [
        [("SDR Activity Funnel", {"fontWeight": "bold", "fontSize": "18pt", "color": PLUM})],
        [("Calls > Connected > Meetings > Opportunities | Q3 2026, 12 weeks, 8 SDRs, 2 teams",
          {"fontSize": "10pt", "color": GREY})]])
    p.slicer(700, 8, 180, 56, "Reps", "team", "Team")
    p.slicer(890, 8, 180, 56, "Reps", "rep_name", "Rep")
    p.slicer(1080, 8, 184, 56, "Weeks", "week_label", "Week")
    p.banner(16, 70, 1248, 28)
    for i, m in enumerate(["Calls", "Connected", "Meetings", "Opportunities", "Opp Attainment"]):
        p.card(16 + i * 250, 104, 238, 74, m)
    p.add("funnel", 16, 186, 404, 218,
          query={"Category": [col("Funnel Stage", "Stage")], "Y": [mea("Stage Count")],
                 "Tooltips": [mea("Stage Conversion")]},
          sort=sort_by(col("Funnel Stage", "Stage Order")),
          objects={"dataPoint": [{"properties": {"fill": color(PLUM)}}],
                   "labels": [{"properties": {"show": lit("true"), "labelDisplayUnits": lit("1D")}}],
                   "percentBarLabel": [{"properties": {"show": lit("true")}}]},
          cont=container("Funnel: calls to opportunities"))
    p.add("clusteredColumnChart", 432, 186, 832, 218,
          query={"Category": [col("Weeks", "week_short")],
                 "Y": [mea("Meetings"), mea("Opportunities")]},
          sort=sort_by(col("Weeks", "week_short")),
          objects={**axis_off_titles(),
                   "dataPoint": [
                       {"properties": {"fill": color(SERIES_1)},
                        "selector": {"metadata": "_Measures.Meetings"}},
                       {"properties": {"fill": color(SERIES_2)},
                        "selector": {"metadata": "_Measures.Opportunities"}}],
                   "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'")}}]},
          cont=container("Meetings and opportunities by week"))
    p.add("pivotTable", 16, 412, 1248, 300,
          query={"Rows": [col("Reps", "rep_name")],
                 "Values": [mea("Calls"), mea("Connect Rate"), mea("Meetings"), mea("Meeting Rate"),
                            mea("Opportunities"), mea("Opp Rate"), mea("Opp Target"),
                            mea("Opp Attainment")]},
          sort=sort_by(mea("Opp Attainment"), "Descending"),
          objects={"values": [{"properties": {"backColor": {"solid": {"color": {"expr": {"Measure": {
              "Expression": {"SourceRef": {"Entity": "_Measures"}}, "Property": "Attainment Background"}}}}}},
              "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}],
                           "metadata": "_Measures.Opp Attainment"}}],
              "columnHeaders": [{"properties": {"fontColor": color(PLUM), "bold": lit("true")}}],
              "rowHeaders": [{"properties": {"fontColor": color(PLUM), "bold": lit("true")}}],
              "grid": [{"properties": {"rowPadding": lit("1D")}}]},
          cont=container("Rep leaderboard (green = at or above opp target, red = under 85%)"))
    pages.append(p)

    # ---------------- Page 2: Rep & week detail
    p = Page("RepWeekDetail", "Rep and Week Detail")
    p.text(16, 2, 660, 64, [
        [("Rep and week detail", {"fontWeight": "bold", "fontSize": "18pt", "color": PLUM})],
        [("Who is on target, how the week-by-week picture changes, and when calls connect",
          {"fontSize": "10pt", "color": GREY})]])
    p.slicer(700, 8, 180, 56, "Reps", "team", "Team")
    p.slicer(890, 8, 180, 56, "Reps", "rep_name", "Rep")
    p.slicer(1080, 8, 184, 56, "Weeks", "week_label", "Week")
    p.banner(16, 70, 1248, 28)
    p.add("pivotTable", 16, 104, 1248, 300,
          query={"Rows": [col("Reps", "rep_name")], "Columns": [col("Weeks", "week_label")],
                 "Values": [mea("Opportunities")]},
          objects={"columnHeaders": [{"properties": {"fontColor": color(PLUM), "bold": lit("true")}}],
                   "rowHeaders": [{"properties": {"fontColor": color(PLUM), "bold": lit("true")}}],
                   "grid": [{"properties": {"rowPadding": lit("1D")}}]},
          cont=container("Opportunities by rep and week"))
    p.add("clusteredBarChart", 16, 412, 404, 300,
          query={"Category": [col("Reps", "rep_name")], "Y": [mea("Opportunities"), mea("Opp Target")]},
          sort=sort_by(mea("Opportunities"), "Descending"),
          objects={**axis_off_titles(),
                   "dataPoint": [{"properties": {"fill": color(SERIES_1)},
                                  "selector": {"metadata": "_Measures.Opportunities"}},
                                 {"properties": {"fill": color(PLUM_4)},
                                  "selector": {"metadata": "_Measures.Opp Target"}}],
                   "labels": [{"properties": {"show": lit("true")}}],
                   "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'")}}]},
          cont=container("Opportunities vs target by rep"))
    p.add("lineChart", 432, 412, 410, 300,
          query={"Category": [col("Weeks", "week_short")], "Y": [mea("Connect Rate")],
                 "Series": [col("Reps", "team")]},
          sort=sort_by(col("Weeks", "week_short")),
          objects={**axis_off_titles(),
                   "lineStyles": [{"properties": {"strokeWidth": lit("3D"), "showMarker": lit("true")}}],
                   "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'")}}]},
          cont=container("Connect rate by week and team (Mid-Market moves to 4-6 pm in W07)"))
    p.add("clusteredColumnChart", 854, 412, 410, 300,
          query={"Category": [col("Activity", "call_hour")], "Y": [mea("Connect Rate")],
                 "Series": [col("Reps", "team")]},
          sort=sort_by(col("Activity", "call_hour")),
          objects={**axis_off_titles(),
                   "categoryAxis": [{"properties": {"axisType": lit("'Categorical'"),
                                                    "showAxisTitle": lit("true"),
                                                    "titleText": lit("'Hour of day'")}}],
                   "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'")}}]},
          cont=container("Connect rate by hour of day"))
    pages.append(p)
    return pages


def build_report():
    wjson(RP / ".platform", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "Report", "displayName": NAME},
        "config": {"version": "2.0", "logicalId": tag("rp-logical")}})
    wjson(RP / "definition.pbir", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
        "version": "4.0", "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
    d = RP / "definition"
    theme_src = ROOT / "powerbi" / "sdr_plum_theme.json"
    wjson(theme_src, {
        "name": "SDR Plum",
        "dataColors": [SERIES_1, SERIES_2, PLUM_3, "#3F7CAC", "#95C2E8", "#81B29A", "#F2CC8F", PLUM_4],
        "background": "#FFFFFF", "foreground": "#1F1A1E", "tableAccent": PLUM,
        "good": "#2E7D32", "neutral": "#9E9E9E", "bad": "#C62828",
        "textClasses": {"title": {"fontFace": "Segoe UI Semibold", "fontSize": 12, "color": PLUM},
                        "callout": {"fontFace": "Segoe UI Semibold", "fontSize": 26, "color": PLUM},
                        "label": {"fontFace": "Segoe UI", "fontSize": 10, "color": "#555555"}}})
    reg = RP / "StaticResources" / "RegisteredResources"
    reg.mkdir(parents=True, exist_ok=True)
    shutil.copy(theme_src, reg / "sdr_plum_theme.json")
    base = (Path.home() / "superstore-sales-analysis" / "powerbi" / "Superstore_Sales_Dashboard.Report"
            / "StaticResources" / "SharedResources" / "BaseThemes" / "CY26SU04.json")
    shared = RP / "StaticResources" / "SharedResources" / "BaseThemes"
    shared.mkdir(parents=True, exist_ok=True)
    if base.exists():
        shutil.copy(base, shared / "CY26SU04.json")
    ver = {"visual": "2.4.0", "report": "3.0.0", "page": "2.3.0"}
    wjson(d / "report.json", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.4.0/schema.json",
        "themeCollection": {
            "baseTheme": {"name": "CY26SU04", "reportVersionAtImport": ver, "type": "SharedResources"},
            "customTheme": {"name": "sdr_plum_theme.json", "reportVersionAtImport": ver,
                            "type": "RegisteredResources"}},
        "objects": {"outspacePane": [{"properties": {"expanded": lit("false")}}]},
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources",
             "items": [{"name": "CY26SU04", "path": "BaseThemes/CY26SU04.json", "type": "BaseTheme"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources",
             "items": [{"name": "sdr_plum_theme.json", "path": "sdr_plum_theme.json", "type": "CustomTheme"}]}],
        "settings": {"useStylableVisualContainerHeader": True, "defaultDrillFilterOtherVisuals": True,
                     "useEnhancedTooltips": False},
        "linguisticSchemaSyncVersion": 2})
    wjson(d / "version.json", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
        "version": "2.0.0"})
    pages = build_pages()
    wjson(d / "pages" / "pages.json", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json",
        "pageOrder": [p.name for p in pages], "activePageName": pages[0].name})
    for p in pages:
        wjson(d / "pages" / p.name / "page.json", {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/1.0.0/schema.json",
            "name": p.name, "displayName": p.display, "displayOption": "FitToPage",
            "height": 720, "width": 1280,
            "objects": {"background": [{"properties": {"color": color(BG), "transparency": lit("0D")}}],
                        "outspace": [{"properties": {"color": color(BG)}}]}})
        for v in p.visuals:
            wjson(d / "pages" / p.name / "visuals" / v["name"] / "visual.json", v)


def main():
    for path in (SM, RP):
        if path.exists():
            shutil.rmtree(path)
    build_model()
    build_report()
    wjson(PBI / f"{NAME}.pbip", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
        "version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
        "settings": {"enableAutoRecovery": True}})
    print("PBIP written to", PBI)


if __name__ == "__main__":
    main()
