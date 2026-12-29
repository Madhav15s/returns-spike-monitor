"""Generate the Power BI project (PBIP: PBIR report + TMDL semantic model).

Reads the CSVs written by export_powerbi.py at refresh time (Power Query, File.Contents).

Run:  python src/build_pbip.py <powerbi_csv_folder> <output_folder> [--theme PATH] [--portable]
Then open <output_folder>/ReturnsMonitor.pbip in Power BI Desktop and press Refresh.

The DataFolder parameter is set to the absolute path of <powerbi_csv_folder>, because Power Query
has no relative paths. --portable writes a placeholder path instead (used for the committed copy,
so it holds no machine-specific path); run without it on your machine before opening the project.
The base theme defaults to assets/Fluent2-CY26SU10.json (Power BI Desktop's default theme file).
"""
from __future__ import annotations

import argparse
import json
import shutil
import uuid
from pathlib import Path

NAME = "ReturnsMonitor"
THEME = "Fluent2-CY26SU10"
VC_SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.13.0/schema.json"
NS = uuid.UUID("6d1f2c3a-9b8e-4c7d-a6f5-1e2d3c4b5a69")  # stable lineage tags across rebuilds


def tag(*parts: str) -> str:
    return str(uuid.uuid5(NS, "/".join(parts)))


def q(name: str) -> str:
    """Quote a TMDL object name when needed."""
    if any(c in name for c in " .=:'\t") or not name:
        return "'" + name.replace("'", "''") + "'"
    return name


# ---- semantic model --------------------------------------------------------------
# column: (name in model, csv header, M type, TMDL dataType, formatString or None)
TABLES = {
    "fact_sales": {
        "file": "fact_sales.csv",
        "desc": "Units sold and returned per week x product x country x customer cohort.",
        "cols": [
            ("week", "week", "type date", "dateTime", "yyyy-mm-dd"),
            ("StockCode", "StockCode", "type text", "string", None),
            ("Country", "Country", "type text", "string", None),
            ("cohort", "cohort", "type text", "string", None),
            ("high_returner", "high_returner", "type text", "string", None),
            ("sold", "sold", "Int64.Type", "int64", "#,##0"),
            ("returned", "returned", "Int64.Type", "int64", "#,##0"),
        ],
        "hidden": {"week", "StockCode"},
        "measures": [
            ("Sold Units", "SUM ( fact_sales[sold] )", "#,##0", "Units sold in the current filter context."),
            ("Returned Units", "SUM ( fact_sales[returned] )", "#,##0", "Units returned (credit-note lines)."),
            ("Return Rate", "DIVIDE ( [Returned Units], [Sold Units] )", "0.00%",
             "Returned units / sold units."),
            ("Platform Return Rate",
             "CALCULATE ( [Return Rate], REMOVEFILTERS () )", "0.00%",
             "Return rate over all data, ignoring every filter: the platform baseline."),
            ("Rate vs Platform", "[Return Rate] - [Platform Return Rate]", "+0.00%;-0.00%;0.00%",
             "Gap to the platform baseline, in percentage points."),
            ("Prev Week Return Rate",
             "VAR _wk = MAX ( dim_week[week] )\nRETURN\n    CALCULATE ( [Return Rate], REMOVEFILTERS ( dim_week ), dim_week[week] = _wk - 7 )",
             "0.00%", "Return rate in the week before the latest week in context."),
            ("WoW Change", "[Return Rate] - [Prev Week Return Rate]", "+0.00%;-0.00%;0.00%",
             "Week-on-week change in return rate, in percentage points. Use it to rank top movers."),
        ],
    },
    "fact_product_week": {
        "file": "fact_product_week.csv",
        "desc": "One row per product x week: units, trailing 8-week baseline, z-score, spike flag and queue.",
        "cols": [
            ("StockCode", "StockCode", "type text", "string", None),
            ("week", "week", "type date", "dateTime", "yyyy-mm-dd"),
            ("sold", "sold", "Int64.Type", "int64", "#,##0"),
            ("returned", "returned", "Int64.Type", "int64", "#,##0"),
            ("baseline_rate", "baseline_rate", "type number", "double", "0.00%"),
            ("expected", "expected", "type number", "double", "#,##0.0"),
            ("excess", "excess", "type number", "double", "#,##0.0"),
            ("z", "z", "type number", "double", "0.0"),
            ("tested", "tested", "type logical", "boolean", None),
            ("flag", "flag", "type logical", "boolean", None),
            ("queue", "queue", "type text", "string", None),
        ],
        "hidden": {"week", "StockCode"},
        "measures": [
            ("Spike Flags",
             "CALCULATE ( COUNTROWS ( fact_product_week ), KEEPFILTERS ( fact_product_week[flag] = TRUE () ) ) + 0",
             "#,##0", "Product-weeks flagged as return spikes."),
            ("Tested Product-Weeks",
             "CALCULATE ( COUNTROWS ( fact_product_week ), KEEPFILTERS ( fact_product_week[tested] = TRUE () ) )",
             "#,##0", "Product-weeks with enough volume to be tested."),
            ("Baseline Rate",
             "DIVIDE ( SUMX ( fact_product_week, fact_product_week[baseline_rate] * fact_product_week[sold] ), "
             "SUMX ( FILTER ( fact_product_week, NOT ISBLANK ( fact_product_week[baseline_rate] ) ), fact_product_week[sold] ) )",
             "0.00%", "Volume-weighted trailing 8-week baseline. For one product it equals that product's baseline."),
        ],
    },
    "anomaly_log": {
        "file": "anomaly_log.csv",
        "desc": "One row per flagged product-week, with drill-down fields and the routing queue.",
        "cols": [
            ("week", "week", "type date", "dateTime", "yyyy-mm-dd"),
            ("StockCode", "StockCode", "type text", "string", None),
            ("Description", "Description", "type text", "string", None),
            ("sold_units", "sold_units", "Int64.Type", "int64", "#,##0"),
            ("returned_units", "returned_units", "Int64.Type", "int64", "#,##0"),
            ("return_rate_pct", "return_rate_%", "type number", "double", "0.0"),
            ("baseline_rate_pct", "baseline_rate_%", "type number", "double", "0.0"),
            ("excess_units", "excess_units", "Int64.Type", "int64", "#,##0"),
            ("z_score", "z_score", "type number", "double", "0.0"),
            ("returning_customers", "returning_customers", "Int64.Type", "int64", "#,##0"),
            ("top_customer_share_pct", "top_customer_share_%", "type number", "double", "0"),
            ("high_returner_customers", "high_returner_customers", "Int64.Type", "int64", "#,##0"),
            ("top_country", "top_country", "type text", "string", None),
            ("queue", "queue", "type text", "string", None),
        ],
        "hidden": set(),
        "measures": [
            ("Anomalies", "COUNTROWS ( anomaly_log )", "#,##0", "Flagged product-weeks in the anomaly log."),
            ("Excess Units", "SUM ( anomaly_log[excess_units] )", "#,##0",
             "Returned units above the expected (baseline x sold) in flagged weeks."),
            ("Account-level Share",
             "DIVIDE ( CALCULATE ( [Anomalies], KEEPFILTERS ( anomaly_log[queue] = \"Account-level\" ) ), [Anomalies] )",
             "0.0%", "Share of flags where one customer made at least 80% of the returns."),
            ("Repeat Offenders",
             "COUNTROWS ( FILTER ( VALUES ( anomaly_log[StockCode] ), CALCULATE ( COUNTROWS ( anomaly_log ) ) >= 2 ) ) + 0",
             "#,##0", "Products flagged in two or more weeks within the current filters (184 over all data)."),
        ],
    },
    "dim_product": {
        "file": "dim_product.csv",
        "desc": "Product (StockCode) list: the stand-in for brand.",
        "cols": [
            ("StockCode", "StockCode", "type text", "string", None),
            ("Description", "Description", "type text", "string", None),
            ("flagged_weeks", "flagged_weeks", "Int64.Type", "int64", "#,##0"),
            ("repeat_anomaly", "repeat_anomaly", "type text", "string", None),
        ],
        "extra_cols": [("Product", "string")],
        "hidden": set(),
        "key": "StockCode",
        "add": ("Product", '[StockCode] & " - " & Text.Trim([Description])'),
        "measures": [],
    },
    "dim_week": {
        "file": "dim_week.csv",
        "desc": "Week calendar (weeks start Monday).",
        "cols": [
            ("week", "week", "type date", "dateTime", "yyyy-mm-dd"),
            ("month", "month", "type date", "dateTime", "mmm yyyy"),
            ("year", "year", "Int64.Type", "int64", "0"),
        ],
        "hidden": set(),
        "key": "week",
        "measures": [],
    },
}

RELATIONSHIPS = [
    ("fact_sales", "StockCode", "dim_product", "StockCode"),
    ("fact_sales", "week", "dim_week", "week"),
    ("fact_product_week", "StockCode", "dim_product", "StockCode"),
    ("fact_product_week", "week", "dim_week", "week"),
    ("anomaly_log", "StockCode", "dim_product", "StockCode"),
    ("anomaly_log", "week", "dim_week", "week"),
]


def m_source(t: dict) -> str:
    cols = t["cols"]
    ncsv = {"fact_sales": 7, "fact_product_week": 11, "anomaly_log": 15, "dim_product": 4, "dim_week": 3}
    renames = [(src, name) for name, src, *_ in cols if src != name]
    keep = ", ".join(f'"{src}"' for _, src, *_ in cols)
    types = ", ".join(f'{{"{name}", {mt}}}' for name, _, mt, *_ in cols)
    lines = [
        "let",
        f'    Source = Csv.Document(File.Contents(DataFolder & "{t["file"]}"), '
        f"[Delimiter = \",\", Columns = {ncsv[t['_name']]}, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),",
        "    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),",
        f"    Selected = Table.SelectColumns(Promoted, {{{keep}}}),",
    ]
    prev = "Selected"
    if renames:
        rn = ", ".join(f'{{"{a}", "{b}"}}' for a, b in renames)
        lines.append(f"    Renamed = Table.RenameColumns(Selected, {{{rn}}}),")
        prev = "Renamed"
    lines.append(f'    Typed = Table.TransformColumnTypes({prev}, {{{types}}}, "en-US")' + ("," if t.get("add") else ""))
    if t.get("add"):
        cname, expr = t["add"]
        lines.append(f'    Labeled = Table.AddColumn(Typed, "{cname}", each {expr}, type text)')
        lines += ["in", "    Labeled"]
    else:
        lines += ["in", "    Typed"]
    return "\n".join(lines)


def table_tmdl(name: str, t: dict) -> str:
    t["_name"] = name
    out = [f"/// {t['desc']}", f"table {q(name)}", f"\tlineageTag: {tag(name)}", ""]
    for mname, expr, fmt, desc in t["measures"]:
        out.append(f"\t/// {desc}")
        if "\n" in expr:
            out.append(f"\tmeasure {q(mname)} =")
            out += ["\t\t\t" + ln for ln in expr.split("\n")]
        else:
            out.append(f"\tmeasure {q(mname)} = {expr}")
        out.append(f"\t\tformatString: {fmt}")
        out.append(f"\t\tlineageTag: {tag(name, 'm', mname)}")
        out.append("")
    for cname, _src, _mt, dt, fmt in t["cols"]:
        out.append(f"\tcolumn {q(cname)}")
        out.append(f"\t\tdataType: {dt}")
        if fmt:
            out.append(f"\t\tformatString: {fmt}")
        if cname in t["hidden"]:
            out.append("\t\tisHidden")
        if t.get("key") == cname:
            out.append("\t\tisKey")
        out.append(f"\t\tlineageTag: {tag(name, 'c', cname)}")
        out.append("\t\tsummarizeBy: none")
        out.append(f"\t\tsourceColumn: {cname}")
        if dt == "dateTime":
            out.append("")
            out.append("\t\tannotation UnderlyingDateTimeDataType = Date")
        out.append("")
    for cname, dt in t.get("extra_cols", []):
        out += [f"\tcolumn {q(cname)}", f"\t\tdataType: {dt}", f"\t\tlineageTag: {tag(name, 'c', cname)}",
                "\t\tsummarizeBy: none", f"\t\tsourceColumn: {cname}", ""]
    out.append(f"\tpartition {q(name)} = m")
    out.append("\t\tmode: import")
    out.append("\t\tsource =")
    out += ["\t\t\t\t" + ln for ln in m_source(t).split("\n")]
    out.append("")
    out.append("\tannotation PBI_ResultType = Table")
    out.append("")
    return "\n".join(out)


WRITTEN: set = set()


def write(path: Path, text: str) -> None:
    WRITTEN.add(path.resolve())
    path.parent.mkdir(parents=True, exist_ok=True)
    # CRLF like Desktop, UTF-8 without BOM
    path.write_bytes(text.replace("\r\n", "\n").replace("\n", "\r\n").encode("utf-8"))


def wjson(path: Path, obj) -> None:
    write(path, json.dumps(obj, indent=2, ensure_ascii=False) + "\n")


def build_model(root: Path, data_folder: str) -> None:
    sm = root / f"{NAME}.SemanticModel"
    wjson(sm / "definition.pbism", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
        "version": "4.2", "settings": {"qnaEnabled": False}})
    wjson(sm / ".platform", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "SemanticModel", "displayName": NAME},
        "config": {"version": "2.0", "logicalId": tag("sm-logical")}})
    d = sm / "definition"
    write(d / "database.tmdl", "database\n\tcompatibilityLevel: 1702\n")
    order = json.dumps(["DataFolder"] + list(TABLES))
    model = ["model Model", "\tculture: en-US", "\tdefaultPowerBIDataSourceVersion: powerBI_V3",
             "\tdiscourageImplicitMeasures", "\tsourceQueryCulture: en-US", "\tdataAccessOptions",
             "\t\tlegacyRedirects", "\t\treturnErrorValuesAsNull", "",
             "annotation __PBI_TimeIntelligenceEnabled = 0", "",
             f"annotation PBI_QueryOrder = {order}", ""]
    model += [f"ref table {q(t)}" for t in TABLES] + [""]
    write(d / "model.tmdl", "\n".join(model))
    folder = data_folder.rstrip("\\/") + "\\"
    write(d / "expressions.tmdl",
          "/// Folder that holds the CSVs written by src/export_powerbi.py. Change it if you move the project.\n"
          f"expression DataFolder = \"{folder.replace(chr(34), chr(34) * 2)}\" meta [IsParameterQuery=true, Type=\"Text\", IsParameterQueryRequired=true]\n"
          f"\tlineageTag: {tag('expr', 'DataFolder')}\n\n\tannotation PBI_ResultType = Text\n")
    rel = []
    for ft, fc, tt, tc in RELATIONSHIPS:
        rel += [f"relationship {tag('rel', ft, fc, tt, tc)}", f"\tfromColumn: {q(ft)}.{q(fc)}",
                f"\ttoColumn: {q(tt)}.{q(tc)}", ""]
    write(d / "relationships.tmdl", "\n".join(rel))
    for name, t in TABLES.items():
        write(d / "tables" / f"{name}.tmdl", table_tmdl(name, t))


# ---- report ----------------------------------------------------------------------
def col(entity: str, prop: str, active: bool = False) -> dict:
    p = {"field": {"Column": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}},
         "queryRef": f"{entity}.{prop}", "nativeQueryRef": prop}
    if active:
        p["active"] = True
    return p


def meas(entity: str, prop: str) -> dict:
    return {"field": {"Measure": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}},
            "queryRef": f"{entity}.{prop}", "nativeQueryRef": prop}


def sort(entity: str, prop: str, kind: str = "Column", direction: str = "Ascending") -> dict:
    return {"sort": [{"field": {kind: {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}},
                      "direction": direction}], "isDefaultSort": True}


def title(text: str) -> dict:
    return {"title": [{"properties": {
        "show": {"expr": {"Literal": {"Value": "true"}}},
        "text": {"expr": {"Literal": {"Value": "'" + text.replace("'", "''") + "'"}}}}}]}


def visual(name, x, y, w, h, z, vtype, query_state, sort_def=None, objects=None, caption=None) -> dict:
    v = {"visualType": vtype, "query": {"queryState": query_state}}
    if sort_def:
        v["query"]["sortDefinition"] = sort_def
    if objects:
        v["objects"] = objects
    if caption:
        v["visualContainerObjects"] = title(caption)
    v["drillFilterOtherVisuals"] = True
    return {"$schema": VC_SCHEMA, "name": name,
            "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z}, "visual": v}


def dropdown() -> dict:
    return {"data": [{"properties": {"mode": {"expr": {"Literal": {"Value": "'Dropdown'"}}}}}]}


PAGES = [
    ("monitor", "Monitor", [
        ("salesKpis", 16, 16, 808, 112, "cardVisual", {"Data": {"projections": [
            meas("fact_sales", "Return Rate"), meas("fact_sales", "Platform Return Rate"),
            meas("fact_sales", "Sold Units"), meas("fact_sales", "Returned Units")]}},
         None, None, "Sales and returns"),
        ("flagKpis", 840, 16, 424, 112, "cardVisual", {"Data": {"projections": [
            meas("fact_product_week", "Spike Flags"), meas("anomaly_log", "Repeat Offenders")]}},
         None, None, "Spike flags (all countries)"),
        ("slicerYear", 16, 144, 300, 72, "slicer", {"Values": {"projections": [col("dim_week", "year", True)]}},
         None, dropdown(), "Year"),
        ("slicerCountry", 332, 144, 300, 72, "slicer", {"Values": {"projections": [col("fact_sales", "Country", True)]}},
         None, dropdown(), "Country (sales and return rate)"),
        ("rateLine", 16, 232, 616, 472, "lineChart", {
            "Category": {"projections": [col("dim_week", "week", True)]},
            "Y": {"projections": [meas("fact_sales", "Return Rate"), meas("fact_sales", "Platform Return Rate")]}},
         sort("dim_week", "week"), None, "Weekly return rate vs platform baseline"),
        ("flagsByQueue", 648, 144, 616, 560, "columnChart", {
            "Category": {"projections": [col("dim_week", "week", True)]},
            "Series": {"projections": [col("anomaly_log", "queue")]},
            "Y": {"projections": [meas("anomaly_log", "Anomalies")]}},
         sort("dim_week", "week"), None, "Spike flags per week by queue (all countries)"),
    ]),
    ("anomalies", "Anomalies", [
        ("slicerQueue", 16, 16, 400, 72, "slicer", {"Values": {"projections": [col("anomaly_log", "queue", True)]}},
         None, dropdown(), "Queue"),
        ("queueDonut", 16, 104, 400, 272, "donutChart", {
            "Category": {"projections": [col("anomaly_log", "queue")]},
            "Y": {"projections": [meas("anomaly_log", "Anomalies")]}},
         None, None, "Flags by queue"),
        ("topContributors", 16, 392, 400, 312, "clusteredBarChart", {
            "Category": {"projections": [col("dim_product", "Product", True)]},
            "Y": {"projections": [meas("anomaly_log", "Excess Units")]}},
         sort("anomaly_log", "Excess Units", "Measure", "Descending"), None,
         "Top contributors: excess returned units"),
        ("anomalyTable", 432, 16, 832, 688, "tableEx", {"Values": {"projections": [
            col("anomaly_log", "week"), col("anomaly_log", "StockCode"), col("anomaly_log", "Description"),
            col("anomaly_log", "sold_units"), col("anomaly_log", "returned_units"),
            col("anomaly_log", "return_rate_pct"), col("anomaly_log", "baseline_rate_pct"),
            col("anomaly_log", "excess_units"), col("anomaly_log", "z_score"),
            col("anomaly_log", "returning_customers"), col("anomaly_log", "top_customer_share_pct"),
            col("anomaly_log", "top_country"), col("anomaly_log", "queue")]}},
         sort("anomaly_log", "excess_units", "Column", "Descending"), None, "Anomaly log"),
    ]),
    ("drilldown", "Drill-down", [
        ("slicerProduct", 16, 16, 616, 72, "slicer", {"Values": {"projections": [col("dim_product", "Product", True)]}},
         None, dropdown(), "Product"),
        ("productKpis", 648, 16, 616, 72, "cardVisual", {"Data": {"projections": [
            meas("fact_sales", "Return Rate"), meas("fact_product_week", "Baseline Rate"),
            meas("anomaly_log", "Anomalies"), meas("anomaly_log", "Excess Units")]}},
         None, None, None),
        ("productLine", 16, 104, 800, 296, "lineChart", {
            "Category": {"projections": [col("dim_week", "week", True)]},
            "Y": {"projections": [meas("fact_sales", "Return Rate"), meas("fact_product_week", "Baseline Rate")]}},
         sort("dim_week", "week"), None, "Return rate vs trailing baseline"),
        ("cohortBars", 832, 104, 432, 296, "clusteredBarChart", {
            "Category": {"projections": [col("fact_sales", "high_returner", True)]},
            "Y": {"projections": [meas("fact_sales", "Return Rate")]}},
         None, None, "Return rate: high-returner customers vs others"),
        ("countryCohortMatrix", 16, 416, 1248, 288, "pivotTable", {
            "Rows": {"projections": [col("fact_sales", "Country")]},
            "Columns": {"projections": [col("fact_sales", "cohort")]},
            "Values": {"projections": [meas("fact_sales", "Return Rate"), meas("fact_sales", "Returned Units")]}},
         sort("fact_sales", "Returned Units", "Measure", "Descending"), None,
         "Return rate by country and customer cohort"),
    ]),
]


# The country slicer filters sales only; flags have no country, so say so explicitly.
INTERACTIONS = {"monitor": [("slicerCountry", "flagKpis"), ("slicerCountry", "flagsByQueue")]}


def build_report(root: Path, theme_src: Path) -> None:
    rp = root / f"{NAME}.Report"
    wjson(rp / "definition.pbir", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
        "version": "4.0", "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
    wjson(rp / ".platform", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "Report", "displayName": NAME},
        "config": {"version": "2.0", "logicalId": tag("report-logical")}})
    dest = rp / "StaticResources" / "SharedResources" / "BaseThemes" / f"{THEME}.json"
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(theme_src, dest)
    WRITTEN.add(dest.resolve())
    d = rp / "definition"
    wjson(d / "version.json", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
        "version": "2.0.0"})
    wjson(d / "report.json", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.3.0/schema.json",
        "themeCollection": {"baseTheme": {"name": THEME, "reportVersionAtImport": {
            "visual": "2.11.0", "report": "3.4.0", "page": "2.3.1"}, "type": "SharedResources"}},
        "resourcePackages": [{"name": "SharedResources", "type": "SharedResources", "items": [
            {"name": THEME, "path": f"BaseThemes/{THEME}.json", "type": "BaseTheme"}]}],
        "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized",
                     "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True,
                     "useEnhancedTooltips": True, "useDefaultAggregateDisplayName": True}})
    wjson(d / "pages" / "pages.json", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json",
        "pageOrder": [p[0] for p in PAGES], "activePageName": PAGES[0][0]})
    for pname, display, visuals in PAGES:
        pd_ = d / "pages" / pname
        page = {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json",
            "name": pname, "displayName": display, "displayOption": "FitToPage", "height": 720, "width": 1280}
        if pname in INTERACTIONS:
            page["visualInteractions"] = [{"source": a, "target": b, "type": "NoFilter"} for a, b in INTERACTIONS[pname]]
        wjson(pd_ / "page.json", page)
        for i, (vname, x, y, w, h, vtype, qs, sd, obj, cap) in enumerate(visuals):
            wjson(pd_ / "visuals" / vname / "visual.json",
                  visual(vname, x, y, w, h, (i + 1) * 1000, vtype, qs, sd, obj, cap))


REPO = Path(__file__).resolve().parent.parent
DEFAULT_THEME = REPO / "assets" / f"{THEME}.json"
PLACEHOLDER = r"C:\path\to\returns-spike-monitor\powerbi"


def main(data_folder: str, out: str, theme: str | Path = DEFAULT_THEME, portable: bool = False) -> None:
    root = Path(out)
    root.mkdir(parents=True, exist_ok=True)
    wjson(root / f"{NAME}.pbip", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
        "version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
        "settings": {"enableAutoRecovery": True}})
    write(root / ".gitignore", "**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")
    build_model(root, PLACEHOLDER if portable else str(Path(data_folder).resolve()))
    build_report(root, Path(theme))
    # remove stale generated files (keep Desktop's .pbi caches), then empty folders (best effort:
    # OneDrive can hold a lock on a folder for a while)
    for sub in (f"{NAME}.Report", f"{NAME}.SemanticModel"):
        for f in sorted((root / sub).rglob("*"), reverse=True):
            if ".pbi" in f.parts:
                continue
            if f.is_file() and f.resolve() not in WRITTEN:
                f.unlink()
            elif f.is_dir() and not any(f.iterdir()):
                try:
                    f.rmdir()
                except OSError:
                    print(f"could not remove empty folder (locked): {f}")
    n = sum(1 for _ in root.rglob("*") if _.is_file())
    print(f"wrote {n} files under {root}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Generate the ReturnsMonitor Power BI project (PBIR + TMDL).")
    ap.add_argument("data_folder", help="folder with the CSVs from export_powerbi.py")
    ap.add_argument("out", help="output folder for the .pbip project")
    ap.add_argument("--theme", default=str(DEFAULT_THEME), help="base theme JSON (default: %(default)s)")
    ap.add_argument("--portable", action="store_true", help="write a placeholder DataFolder path")
    a = ap.parse_args()
    main(a.data_folder, a.out, a.theme, a.portable)
