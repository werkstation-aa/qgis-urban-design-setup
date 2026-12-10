"""
Land Use Plan automation: Shapefile -> Excel database -> PowerPoint tables/charts.

    py lup_pipeline.py                                  # uses defaults below
    py lup_pipeline.py --shp "Shapefile\\X.shp" --site-total 5000000 --out Output

Steps
  1. Read the land-use polygons and their attributes (pyshp, no GDAL needed).
  2. Write an Excel workbook:
       Source      raw attribute table (+ geometry area check)
       Overall MP  Saleable / Non-Saleable summary, industrial breakdown, population
       Phasing     area per phase x SUBZONA, plus Green / Parcel / Road per phase
       Intensitas  parcel intensity (BCR, FAR, height, GOSR, GFA = FAR x area)
       Checks      data-quality warnings
     Summary sheets use SUMIFS formulas on Source, so pasting new data into
     Source updates them in Excel.
  3. Write a PowerPoint deck with the two table + chart slides from the sample.
"""

import argparse
import math
import os
import sys
from itertools import cycle, groupby
from collections import OrderedDict, defaultdict
from itertools import product

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))

# --------------------------------------------------------------------------
# CONFIGURATION
# --------------------------------------------------------------------------
def _first_shp(folder):
    try:
        return next(os.path.join(folder, f) for f in sorted(os.listdir(folder)) if f.lower().endswith(".shp"))
    except (OSError, StopIteration):
        return os.path.join(folder, "LandUse.shp")


DEFAULT_SHP = _first_shp(os.path.join(HERE, "Shapefile"))  # first shapefile in Shapefile\
DEFAULT_OUT = os.path.join(HERE, "Output")
DEFAULT_TEMPLATE = os.path.join(HERE, "LUP_template.pptx")

# Site area used for GRAND TOTAL. Road takes the remainder of the site total.
# Set to None to use the plain sum of the shapefile instead.
SITE_TOTAL_SQM = 5_000_000

# Number style for the slides: "id" -> 3.151.645 / 315,16   "en" -> 3,151,645 / 315.16
NUMBER_STYLE = "id"

# Attribute field names in the shapefile
F_TYPE, F_SUBZ, F_INDT = "Type", "SUBZONA", "IND_TYPE"
F_AREA, F_PHASE, F_PARCEL = "Area_sqm", "Phase", "Parcel_ID"
F_POP, F_POPTYPE = "Pop_Total", "Pop_Type"
F_BCR, F_FAR, F_HEIGHT, F_GOSR, F_GFA = "BCR (%)", "FAR", "Max Height", "GOSR (%)", "GFA_sqm"
ROAD = "Road"
SALEABLE, NON_SALEABLE = "Saleable", "Non-Saleable"

# Table order (unknown categories are appended at the end of their group)
SALEABLE_ORDER = ["Industrial", "Hotel", "Commercial", "MICE", "Residential",
                  "Dormitory", "Office", "Port"]
NON_SALEABLE_ORDER = ["Public Amenity", "Golf", "Green", "Road", "Utility"]
# Order of slices in the pie charts (clockwise from 12 o'clock)
CHART_ORDER = ["Golf", "Green", "Public Amenity", "Road", "Utility",
               "Commercial", "Dormitory", "Hotel", "Industrial", "MICE",
               "Residential", "Office", "Port"]

COLORS = {  # land-use colours from the sample deck
    "Industrial": "ADDDF7", "Hotel": "CD0000", "Commercial": "FF6D6D",
    "MICE": "833232", "Residential": "FFEF82", "Dormitory": "FFDF00",
    "Office": "BA3B5D", "Port": "544CC3", "Public Amenity": "9963CC",
    "Golf": "346E2B", "Green": "58BA48", "Road": "FFFFFF", "Utility": "999999",
    # industrial types
    "Light Industry": "43AFD0", "Medium Industry": "A63A23",
    "Heavy Industry": "DAD41C", "Agro Processing": "8B5729",
    "Food Processing": "CA8B5A", "Logistics": "DFC664",
}
FALLBACK_COLORS = ["4E79A7", "F28E2B", "76B7B2", "EDC948", "B07AA1",
                   "FF9DA7", "9C755F", "BAB0AC", "59A14F", "E15759"]
GROUP_COLORS = {SALEABLE: "B89128", NON_SALEABLE: "92D050"}
SALEABLE_HDR, NON_SALEABLE_HDR, SUBTOTAL_GREY = "767171", "92D050", "BFBFBF"

SHORT = {  # chart labels
    "Industrial": "Industry", "Residential": "Resi", "Public Amenity": "Amenity",
    "Light Industry": "Light", "Medium Industry": "Medium", "Heavy Industry": "Heavy",
    "Agro Processing": "Agro", "Food Processing": "Food",
}

_fallback = cycle(FALLBACK_COLORS)
BASE_COLORS = dict(COLORS)


def set_palette(mapping=None):
    """Use `mapping` {category: HEX} on top of the project palette (from lup_colors)."""
    global _fallback
    COLORS.clear()
    COLORS.update(BASE_COLORS)
    COLORS.update(mapping or {})
    _fallback = cycle(FALLBACK_COLORS)


def color_of(name):
    if name not in COLORS:
        COLORS[name] = next(_fallback)
    return COLORS[name]


def is_dark(hex_):
    r, g, b = (int(hex_[i:i + 2], 16) for i in (0, 2, 4))
    return (0.299 * r + 0.587 * g + 0.114 * b) < 150


# --------------------------------------------------------------------------
# 1. READ SHAPEFILE
# --------------------------------------------------------------------------
def polygon_area(shape):
    """Planar area of a pyshp polygon (outer rings clockwise, holes counter-clockwise)."""
    pts, parts = shape.points, list(shape.parts) + [len(shape.points)]
    total = 0.0
    for a, b in zip(parts[:-1], parts[1:]):
        ring = pts[a:b]
        s = sum(x1 * y2 - x2 * y1 for (x1, y1), (x2, y2) in zip(ring, ring[1:] + ring[:1]))
        total += -s / 2.0  # clockwise outer ring -> positive
    return abs(total)


def read_shapefile(path):
    import shapefile  # pyshp; only needed when not running inside QGIS
    for enc in ("utf-8", "latin-1"):
        try:
            sf = shapefile.Reader(path, encoding=enc)
            fields = [f[0] for f in sf.fields[1:]]
            rows = []
            for sr in sf.iterShapeRecords():
                rec = dict(zip(fields, sr.record))
                rec["_geom_area"] = polygon_area(sr.shape)
                rows.append(rec)
            return fields, rows
        except UnicodeDecodeError:
            continue
    raise RuntimeError("Could not decode " + path)


def clean(v):
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def num(v):
    try:
        return float(v) if v not in (None, "") else 0.0
    except (TypeError, ValueError):
        return 0.0


# --------------------------------------------------------------------------
# 2. AGGREGATE
# --------------------------------------------------------------------------
def ordered(keys, preferred):
    keys = [k for k in keys if k]
    return [k for k in preferred if k in keys] + sorted(k for k in keys if k not in preferred)


def group_key(value):
    value = clean(value)
    return "(unspecified)" if value is None else str(value)


def summarise(rows, site_total):
    by = defaultdict(float)
    ind = defaultdict(float)
    ind_by_group = defaultdict(lambda: defaultdict(float))
    pop = defaultdict(float)
    for r in rows:
        a = num(r.get(F_AREA))
        group, sub = group_key(r.get(F_TYPE)), group_key(r.get(F_SUBZ))
        by[group, sub] += a
        if sub == "Industrial":
            subtype = group_key(r.get(F_INDT))
            ind[subtype] += a
            ind_by_group[group][subtype] += a
        if clean(r.get(F_POPTYPE)):
            pop[group_key(r.get(F_POPTYPE))] += num(r.get(F_POP))
    shp_total = sum(by.values())
    total = site_total if site_total else shp_total
    road_adj = total - shp_total          # rounding / plug difference goes to Road
    keys = {group for group, sub in by}
    roads = [group for group, sub in by if sub == ROAD]
    adjustment_label = ROAD
    if NON_SALEABLE in roads or keys and keys <= {SALEABLE, NON_SALEABLE}:
        adjustment_group = NON_SALEABLE
    elif len(roads) == 1:
        adjustment_group = roads[0]
    else:
        adjustment_group = adjustment_label = "Site adjustment"
        while adjustment_group in keys:
            adjustment_group += " (adjustment)"
    if road_adj or (adjustment_group == NON_SALEABLE and NON_SALEABLE in keys):
        by[adjustment_group, adjustment_label] += road_adj
    groups = OrderedDict()
    for group in ordered({g for g, s in by}, [SALEABLE, NON_SALEABLE]):
        preferred = SALEABLE_ORDER if group == SALEABLE else NON_SALEABLE_ORDER if group == NON_SALEABLE else []
        groups[group] = OrderedDict((sub, by[group, sub]) for sub in
                                    ordered({s for g, s in by if g == group}, preferred))
    spellings = defaultdict(set)
    for field in (F_TYPE, F_SUBZ, F_INDT, F_PHASE, F_POPTYPE):
        for row in rows:
            value = group_key(row.get(field))
            spellings[field, value.casefold()].add(value)
    exact_values = {value for forms in spellings.values() if len(forms) > 1 for value in forms}
    return dict(sale=groups.get(SALEABLE, {}), nons=groups.get(NON_SALEABLE, {}), groups=groups,
                exact_values=exact_values,
                ind_by_group={g: dict(sorted(items.items())) for g, items in ind_by_group.items()},
                total=total, shp_total=shp_total, road_adj=road_adj,
                adjustment_group=adjustment_group, adjustment_label=adjustment_label,
                ind=OrderedDict(sorted(ind.items())), pop=OrderedDict(sorted(pop.items())),
                other={})


def phasing_data(rows, S):
    """{phase: {SUBZONA: sqm}}; the Road adjustment goes to the last phase (as in Excel)."""
    acc = defaultdict(lambda: defaultdict(float))
    for r in rows:
        phase = clean(r.get(F_PHASE))
        acc[str(phase) if phase is not None else "(No phase)"][group_key(r.get(F_SUBZ))] += num(r.get(F_AREA))
    phases = sorted(acc)
    real = [p for p in phases if p != "(No phase)"]
    out = OrderedDict()
    for p in phases:
        subs = acc[p]
        if S["road_adj"] and p == (real or phases)[-1]:
            subs[S["adjustment_label"]] += S["road_adj"]
        out[p] = OrderedDict((s, subs[s]) for s in ordered(set(subs), CHART_ORDER))
    return out


def intensity_rows(rows):
    """Parcel rows for the Intensitas sheet, grouped Type > SUBZONA > Parcel_ID."""
    out = []
    parcels = defaultdict(lambda: defaultdict(list))
    for row in rows:
        if clean(row.get(F_PARCEL)) is not None:
            parcels[group_key(row.get(F_TYPE))][group_key(row.get(F_SUBZ))].append(row)
    for t in ordered(parcels, [SALEABLE, NON_SALEABLE]):
        for s in ordered(parcels[t], SALEABLE_ORDER + NON_SALEABLE_ORDER):
            for r in sorted(parcels[t][s], key=lambda q: str(q[F_PARCEL])):
                area = num(r.get(F_AREA))
                far, bcr, gfa = (clean(r.get(f)) for f in (F_FAR, F_BCR, F_GFA))
                out.append(dict(Type=t, SUBZONA=s, Parcel_ID=r[F_PARCEL], Phase=clean(r.get(F_PHASE)),
                                BCR=bcr, FAR=far, MaxH=clean(r.get(F_HEIGHT)), GOSR=clean(r.get(F_GOSR)),
                                Area=area, SourceGFA=gfa,
                                GFA=num(gfa) if gfa is not None else (num(far) * area if far is not None else None),
                                Footprint=num(bcr) / 100 * area if bcr is not None else None,
                                Pop=clean(r.get(F_POP))))
    return out


# --------------------------------------------------------------------------
# 3. EXCEL
# --------------------------------------------------------------------------
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="000000")
HDR_FONT = Font(bold=True, color="FFFFFF")
FMT_SQM, FMT_HA, FMT_PCT = "#,##0", "#,##0.00", "0.0%"


def fill(hex_):
    return PatternFill("solid", fgColor=hex_)


def header(ws, row, col, labels):
    for i, h in enumerate(labels):
        c = ws.cell(row, col + i, h)
        c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def colored_label(cell, hex_, bold=False):
    if cell.data_type == "f":
        cell.data_type = "s"
    cell.fill = fill(hex_)
    cell.font = Font(bold=bold, color="FFFFFF" if is_dark(hex_) else "000000")
    cell.border = BOX


PIVOT_SHEETS = ["Overall MP", "Industrial", "Phasing", "Intensitas", "Population"]
SOURCE_TABLE = "tblSource"


def _cf_value_rules(ws, ref, scheme):
    """Conditional formatting: one 'cell value = X' rule per category -> fill + readable font."""
    from openpyxl.formatting.rule import CellIsRule
    for value, hx in scheme.items():
        txt = '"' + str(value).replace('"', '""') + '"'
        ws.conditional_formatting.add(ref, CellIsRule(
            operator="equal", formula=[txt], fill=PatternFill("solid", fgColor=hx, bgColor=hx),
            font=Font(color="FFFFFF" if is_dark(hx) else "000000")))


def _sumifs(amount, *ranges_and_values, exact_values=()):
    """Build exact, literal criteria, including blank records under the display label."""
    choices = []
    for cell_range, value in ranges_and_values:
        escaped = value.replace("~", "~~").replace("*", "~*").replace("?", "~?").replace('"', '""')
        criteria = [f'{cell_range},"={escaped}"']
        if value in ("(unspecified)", "(No phase)"):
            criteria.append(f'{cell_range},"="')
        choices.append(criteria)
    if any(value in exact_values for _, value in ranges_and_values):
        factors = []
        for cell_range, value in ranges_and_values:
            quoted = value.replace('"', '""')
            match = f'EXACT({cell_range}&"","{quoted}")'
            if value in ("(unspecified)", "(No phase)"):
                match = f'({match}+({cell_range}=""))'
            factors.append(f"--({match})")
        return "=SUMPRODUCT(" + ",".join([amount] + factors) + ")"
    return "=" + "+".join(f"SUMIFS({amount},{','.join(args)})" for args in product(*choices))


def _industrial_chart(wb, fields, S):
    if not S["ind"]:
        return
    from openpyxl.chart import PieChart, Reference
    from openpyxl.chart.series import DataPoint
    ws = wb.create_sheet("Industrial chart")
    header(ws, 1, 1, ["Industrial type", "Area (sqm)"])

    def source(field):
        escaped = "".join(("'" if ch in "[]#'@" else "") + ch for ch in field)
        return f"{SOURCE_TABLE}[{escaped}]"

    pie = PieChart()
    for row, subtype in enumerate(S["ind"], 2):
        colored_label(ws.cell(row, 1, subtype), color_of(subtype))
        criteria = [(source(F_SUBZ), "Industrial")]
        if F_INDT in fields:
            criteria.append((source(F_INDT), subtype))
        ws.cell(row, 2, _sumifs(source(F_AREA), *criteria, exact_values=S["exact_values"])).number_format = FMT_SQM
    pie.add_data(Reference(ws, min_col=2, min_row=1, max_row=ws.max_row), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
    for idx, subtype in enumerate(S["ind"]):
        point = DataPoint(idx=idx)
        point.graphicalProperties.solidFill = color_of(subtype)
        pie.series[0].data_points.append(point)
    pie.title = "Industrial area by type"
    ws.add_chart(pie, "D2")
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 16


def _base_workbook(fields, rows, S, colors):
    """Source (raw attribute table as an Excel table), Colours legend, Checks."""
    wb = Workbook()
    src = wb.active
    src.title = "Source"
    real = [f for f in fields if any(f in r for r in rows)]  # fields that exist in the layer
    src.append(real)
    for i, r in enumerate(rows, start=2):
        for j, field in enumerate(real, start=1):
            cell = src.cell(i, j, clean(r.get(field)))
            if cell.data_type == "f":
                cell.data_type = "s"
    n = len(rows) + 1
    last = get_column_letter(len(real))
    from openpyxl.worksheet.table import Table, TableStyleInfo
    tbl = Table(displayName=SOURCE_TABLE, ref=f"A1:{last}{n}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
    src.add_table(tbl)
    _industrial_chart(wb, real, S)
    src.freeze_panes = "A2"
    for j, f in enumerate(real, start=1):
        src.column_dimensions[get_column_letter(j)].width = max(10, min(30, len(f) + 4))
    # colour coding by value (conditional formatting)
    col = {f: get_column_letter(j) for j, f in enumerate(real, start=1)}
    if colors["field"] in col:
        _cf_value_rules(src, f"{col[colors['field']]}2:{col[colors['field']]}{n}", colors["scheme"])
    if F_SUBZ in col and colors["field"] != F_SUBZ:
        _cf_value_rules(src, f"{col[F_SUBZ]}2:{col[F_SUBZ]}{n}", colors["groups"])
    if F_INDT in col:
        _cf_value_rules(src, f"{col[F_INDT]}2:{col[F_INDT]}{n}", {k: color_of(k) for k in S["ind"]})
    if F_TYPE in col:
        _cf_value_rules(src, f"{col[F_TYPE]}2:{col[F_TYPE]}{n}", GROUP_COLORS)

    # colour legend
    lg = wb.create_sheet("Colours")
    lg["A1"] = f"COLOUR CODING - field '{colors['field']}'"
    lg["A1"].font = Font(bold=True, size=13)
    header(lg, 3, 1, [colors["field"], "Colour", "HEX", "RGB", "Source", "Library match", "Features", "Area (sqm)"])
    cnt, area = defaultdict(int), defaultdict(float)
    for r in rows:
        v = r.get(colors["field"])
        if v not in (None, ""):
            cnt[str(v).strip()] += 1
            area[str(v).strip()] += num(r.get(F_AREA))
    import lup_colors as LC
    i = 4
    for v, inf in colors["info"].items():
        hx = inf["hex"]
        e = inf.get("lib_entry")
        vals = [v, "", "#" + hx, LC.hex_to_rgb_text(hx), LC.source_text(inf),
                f"{e['kode_sz'] or e['kode_z']} {e['subzona'] or e['zona']} ({e['hex']})" if e else "-",
                cnt[v], area[v]]
        for j, val in enumerate(vals, start=1):
            c = lg.cell(i, j, val)
            c.border = BOX
        colored_label(lg.cell(i, 1), hx)
        lg.cell(i, 2).fill = fill(hx)
        lg.cell(i, 8).number_format = FMT_SQM
        i += 1
    if colors["field"] != F_SUBZ and colors["groups"]:
        i += 1
        lg.cell(i, 1, f"{F_SUBZ} rows on pivots / slides (colour of their main {colors['field']})").font = Font(bold=True)
        i += 1
        header(lg, i, 1, [F_SUBZ, "Colour", "HEX"])
        for k, hx in colors["groups"].items():
            i += 1
            colored_label(lg.cell(i, 1, k), hx)
            lg.cell(i, 2).fill = fill(hx)
            lg.cell(i, 3, "#" + hx)
    for c, w in zip("ABCDEFGH", [30, 9, 10, 13, 26, 48, 10, 14]):
        lg.column_dimensions[c].width = w

    # checks
    ck = wb.create_sheet("Checks")
    header(ck, 1, 1, ["Check", "Result"])
    issues = data_checks(rows, S)
    for i, (k, v) in enumerate(issues, start=2):
        ck.cell(i, 1, k)
        ck.cell(i, 2, v)
    r0 = len(issues) + 4
    ck.cell(r0 - 1, 1, "Area check per polygon (attribute vs polygon geometry)").font = Font(bold=True)
    header(ck, r0, 1, ["Parcel / Layer", "Area_sqm (attribute)", "Polygon area (sqm)", "Difference"])
    for k, r in enumerate(rows, start=r0 + 1):
        ck.cell(k, 1, clean(r.get(F_PARCEL)) or clean(r.get("Layer")))
        ck.cell(k, 2, num(r.get(F_AREA))).number_format = "#,##0.00"
        ck.cell(k, 3, round(r["_geom_area"], 2)).number_format = "#,##0.00"
        ck.cell(k, 4, f"=C{k}-B{k}").number_format = "#,##0.00"
    for c, w in zip("ABCD", [45, 60, 20, 14]):
        ck.column_dimensions[c].width = w
    return wb, issues, real


def write_excel(path, fields, rows, S, site_total, colors, pivots=True, log=print):
    """Source sheet = raw attributes; summary sheets = Excel pivot tables on the Source
    table (built by Excel itself). Without Excel: SUMIFS formula sheets instead."""
    if pivots and S["exact_values"]:
        log("Using formula sheets because Excel pivots merge names that differ only by case.")
        pivots = False
    if pivots:
        wb, issues, real = _base_workbook(fields, rows, S, colors)
        for k, name in enumerate(PIVOT_SHEETS):
            wb.create_sheet(name, k)
        wb.active = 0
        wb.save(path)
        try:
            build_pivots(path, real, S, site_total, colors, log)
            return issues
        except Exception as e:  # no Excel / COM problem -> formula version
            log(f"Pivot tables need Microsoft Excel ({type(e).__name__}: {e}). Writing formula sheets instead.")
    wb, issues, real = _base_workbook(fields, rows, S, colors)
    _formula_sheets(wb, real, rows, S, site_total)
    for k, name in enumerate(["Overall MP", "Phasing", "Intensitas"]):
        wb.move_sheet(name, k - wb.sheetnames.index(name))
    wb.active = 0
    wb.save(path)
    return issues


def build_pivots(path, fields, S, site_total, colors, log=print):
    """Open the workbook in Excel (hidden) and add pivot tables on the Source table."""
    import comtypes
    import comtypes.client
    try:
        comtypes.CoInitialize()
    except OSError:
        pass
    import gc
    xl = comtypes.client.CreateObject("Excel.Application", dynamic=True)
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.ScreenUpdating = False
        _pivots_in_excel(xl, path, fields, S, site_total, colors, log)
    finally:
        gc.collect()  # release every workbook/pivot proxy while Excel is still running
        xl.Quit()
        del xl
        gc.collect()


def _pivots_in_excel(xl, path, fields, S, site_total, colors, log):
    wb = None
    try:
        # pivot field number formats are read in the local notation
        dec, th = xl.International(3), xl.International(4)
        F_INT, F_2, F_PCT = f"#{th}##0", f"#{th}##0{dec}00", f"0{dec}0%"
        wb = xl.Workbooks.Open(os.path.abspath(path))
        source = wb.Worksheets("Source").ListObjects(SOURCE_TABLE)
        columns = {field: f"RC{i}" for i, field in enumerate(fields, 1)}
        have = set(fields)

        def calculated_column(label, formula):
            existing = {name.casefold() for name in have}
            candidate = label
            number = 2
            while candidate.casefold() in existing:
                candidate = f"{label} {number}"
                number += 1
            column = source.ListColumns.Add()
            column.Name = candidate
            column.DataBodyRange.FormulaR1C1 = "=" + formula
            name = str(column.Name)
            have.add(name)
            return name

        area_ref = columns[F_AREA]
        ha_field = calculated_column("Report hectares", f"{area_ref}/10000")
        gfa_field, footprint_field = F_GFA, None
        if F_FAR in columns:
            far_ref = columns[F_FAR]
            formula = f'IF({far_ref}="","",{far_ref}*{area_ref})'
            if F_GFA in columns:
                gfa_ref = columns[F_GFA]
                formula = f'IF({gfa_ref}="",{formula},{gfa_ref})'
            gfa_field = calculated_column("Report floor area", formula)
        if F_BCR in columns:
            bcr_ref = columns[F_BCR]
            footprint_field = calculated_column("Report footprint", f'IF({bcr_ref}="","",{bcr_ref}*{area_ref}/100)')
        xl.Calculate()
        pc = wb.PivotCaches().Create(1, SOURCE_TABLE, 5)  # xlDatabase, table -> grows with the data
        SUM, MAX, PCT_TOTAL, PCT_COL = -4157, -4136, 8, 7

        def bgr(hx):
            return int(hx[0:2], 16) + int(hx[2:4], 16) * 256 + int(hx[4:6], 16) * 65536

        def colour_column(ws, pt, field, scheme):
            if field not in have or not scheme:
                return
            try:
                c = pt.PivotFields(field).DataRange.Column
            except Exception:
                return
            col = ws.Columns(c)
            for value, hx in scheme.items():
                fc = col.FormatConditions.Add(1, 3, '="' + str(value).replace('"', '""') + '"')
                fc.Interior.Color = bgr(hx)
                fc.Font.Color = bgr("FFFFFF" if is_dark(hx) else "000000")
                fc.StopIfTrue = False

        def order_items(pt, field, order):
            pos = 1
            for name in order:
                try:
                    pt.PivotFields(field).PivotItems(name).Position = pos
                    pos += 1
                except Exception:
                    pass

        def make(sheet, name, title, rows_, data, page=None, subtotal_fields=()):
            ws = wb.Worksheets(sheet)
            ws.Range("A1").Value2 = title
            ws.Range("A1").Font.Bold = True
            ws.Range("A1").Font.Size = 13
            pt = pc.CreatePivotTable(ws.Range("A4"), name)
            pt.RowAxisLayout(1)  # tabular
            pt.TableStyle2 = "PivotStyleLight16"
            for i, f in enumerate(rows_):
                pf = pt.PivotFields(f)
                pf.Orientation = 1
                pf.Position = i + 1
            if page and page[0] in have:
                pf = pt.PivotFields(page[0])
                pf.Orientation = 3
                try:
                    pf.CurrentPage = page[1]
                except Exception:
                    pass
            for field, caption, func, calc, fmt in data:
                if field not in have:
                    continue
                if caption.casefold() in {name.casefold() for name in have}:
                    caption += " "
                df = pt.AddDataField(pt.PivotFields(field), caption, func)
                if calc:
                    df.Calculation = calc
                df.NumberFormat = fmt
            for f in rows_:
                if f not in subtotal_fields:
                    try:
                        pt.PivotFields(f).Subtotals = (False,) * 12
                    except Exception:
                        pass
            for f in (F_TYPE, F_SUBZ, F_INDT):
                if f in rows_:
                    colour_column(ws, pt, f, {F_TYPE: GROUP_COLORS, F_SUBZ: colors["groups"],
                                              F_INDT: {k: color_of(k) for k in S["ind"]}}[f])
            if colors["field"] in rows_ and colors["field"] not in (F_TYPE, F_SUBZ, F_INDT):
                colour_column(ws, pt, colors["field"], colors["scheme"])
            if F_TYPE in rows_:
                order_items(pt, F_TYPE, S["groups"])
            if F_SUBZ in rows_:
                order_items(pt, F_SUBZ, SALEABLE_ORDER + NON_SALEABLE_ORDER)
            ws.Range("A3:N3000").Columns.AutoFit()  # not row 1: the title would widen column A
            return ws, pt

        area = [(F_AREA, "Area (sqm)", SUM, None, F_INT),
                (ha_field, "Area (Ha)", SUM, None, F_2),
                (F_AREA, "% of total", SUM, PCT_TOTAL, F_PCT)]
        ws, pt = make("Overall MP", "ptOverall", "OVERALL MASTERPLAN - LAND USE (pivot of Source)",
                      [F_TYPE, F_SUBZ], area, subtotal_fields=(F_TYPE,))
        # site total block (Road plug used on the slides)
        c0 = pt.TableRange2.Column + pt.TableRange2.Columns.Count + 1
        cells = [("Site total (sqm)", site_total or "=" + ws.Cells(6, c0 + 1).Address()),
                 ("Total in data (sqm)", '=GETPIVOTDATA("Area (sqm)",$A$4)'),
                 (f"Adjustment to {S['adjustment_label']} on slides", f"={ws.Cells(5, c0 + 1).Address()}-{ws.Cells(6, c0 + 1).Address()}")]
        for k, (lab, val) in enumerate(cells):
            ws.Cells(5 + k, c0).Value2 = lab
            if isinstance(val, str):
                ws.Cells(5 + k, c0 + 1).Formula = val
            else:
                ws.Cells(5 + k, c0 + 1).Value2 = val
            ws.Cells(5 + k, c0 + 1).NumberFormat = F_2 if k == 2 else F_INT
        ws.Cells(4, c0).Value2 = "Site total check"
        ws.Cells(4, c0).Font.Bold = True
        ws.Columns(c0).AutoFit()
        ws.Columns(c0 + 1).ColumnWidth = 14

        if F_INDT in have and S["ind"]:
            make("Industrial", "ptIndustrial", "INDUSTRIAL BREAKDOWN (pivot of Source, filtered to Industrial)",
                 [F_INDT], [(F_AREA, "Area (sqm)", SUM, None, F_INT), (ha_field, "Area (Ha)", SUM, None, F_2),
                            (F_AREA, "% of Industrial", SUM, PCT_COL, F_PCT)], page=(F_SUBZ, "Industrial"))
        if F_PHASE in have:
            make("Phasing", "ptPhasing", "PHASING (pivot of Source)", [F_PHASE, F_SUBZ], area,
                 subtotal_fields=(F_PHASE,))
        if F_PARCEL in have:
            make("Intensitas", "ptIntensitas", "INTENSITAS - parcel intensity (pivot of Source)",
                 [F_TYPE, F_SUBZ, F_PARCEL],
                 [(F_BCR, "BCR (%) ", MAX, None, "0"), (F_FAR, "FAR ", MAX, None, f"0{dec}0#"),
                  (F_HEIGHT, "Max Height ", MAX, None, "0"), (F_GOSR, "GOSR (%) ", MAX, None, "0"),
                  (F_AREA, "Area (sqm)", SUM, None, F_INT), (ha_field, "Area (Ha)", SUM, None, F_2),
                  (gfa_field, "GFA (sqm)", SUM, None, F_INT),
                  (footprint_field, "Max footprint (sqm)", SUM, None, F_INT),
                  (F_POP, "Population", SUM, None, F_INT)],
                 subtotal_fields=(F_TYPE,))
        if F_POPTYPE in have and F_POP in have:
            make("Population", "ptPopulation", "POPULATION (pivot of Source)", [F_POPTYPE],
                 [(F_POP, "Population", SUM, None, F_INT)])
        for name in PIVOT_SHEETS:  # drop sheets whose pivot could not be built
            ws = wb.Worksheets(name)
            if ws.PivotTables().Count == 0:
                ws.Delete()
        wb.Worksheets(1).Activate()
        wb.Save()
        log("Pivot tables built in Excel (refresh with Data > Refresh All after editing Source).")
    finally:
        if wb is not None:
            wb.Close(False)


def _formula_sheets(wb, fields, rows, S, site_total):
    n = len(rows) + 1

    def rng(field):  # missing optional field -> an empty column (SUMIFS then finds nothing)
        j = fields.index(field) + 1 if field in fields else len(fields) + 2
        L = get_column_letter(j)
        return f"Source!${L}$2:${L}${n}"

    AREA, TYPE, SUBZ, INDT = rng(F_AREA), rng(F_TYPE), rng(F_SUBZ), rng(F_INDT)
    PHASE = rng(F_PHASE)

    # ---- Overall MP -----------------------------------------------------
    mp = wb.create_sheet("Overall MP")
    mp["A1"] = "OVERALL MASTERPLAN - LAND USE SUMMARY"
    mp["A1"].font = Font(bold=True, size=14)
    header(mp, 3, 1, ["Land Use", "Area (sqm)", "Area (Ha)", "%"])
    r = 4
    total_row_placeholder = []

    def write_line(row, label, area_formula, hex_=None, bold=False, label_fill=None):
        c = mp.cell(row, 1, label)
        if hex_:
            colored_label(c, hex_, bold)
        else:
            c.font = Font(bold=bold)
            c.border = BOX
        mp.cell(row, 2, area_formula).number_format = FMT_SQM
        mp.cell(row, 3, f"=B{row}/10000").number_format = FMT_HA
        mp.cell(row, 4, "=B{0}/$B$TOTAL".format(row)).number_format = FMT_PCT
        total_row_placeholder.append(mp.cell(row, 4))
        for col in (2, 3, 4):
            mp.cell(row, col).border = BOX
            mp.cell(row, col).font = Font(bold=bold, color="FFFFFF" if label_fill and is_dark(label_fill) else "000000")
            if label_fill:
                mp.cell(row, col).fill = fill(label_fill)

    for group, subs in S["groups"].items():
        first, last = r + 1, r + len(subs)
        hx = GROUP_COLORS.get(group) or color_of(group)
        write_line(r, group, f"=SUM(B{first}:B{last})", hx, True, hx)
        for row, sub in enumerate(subs, first):
            formula = _sumifs(AREA, (TYPE, group), (SUBZ, sub), exact_values=S["exact_values"])
            if (group, sub) == (S["adjustment_group"], S["adjustment_label"]):
                formula += "+$B$ADJ"
            write_line(row, sub, formula, color_of(sub))
        r = last + 2

    total_row = r
    data_sum = f"SUM({AREA})"
    write_line(r, "GRAND TOTAL", site_total if site_total else f"={data_sum}", "000000", True, "000000")
    r += 2
    mp.cell(r, 1, "Site total (input)").font = Font(italic=True)
    mp.cell(r, 2, site_total if site_total else "(sum of data)")
    mp.cell(r + 1, 1, "Total in shapefile").font = Font(italic=True)
    mp.cell(r + 1, 2, f"={data_sum}").number_format = FMT_SQM
    mp.cell(r + 2, 1, f"Adjustment to {S['adjustment_label']}").font = Font(italic=True)
    adj_row = r + 2
    mp.cell(adj_row, 2, f"=B{total_row}-B{r + 1}").number_format = "#,##0.00"
    for row in mp.iter_rows(min_col=2, max_col=4):
        for c in row:
            if c.data_type == "f":
                c.value = c.value.replace("$TOTAL", f"${total_row}").replace("$ADJ", f"${adj_row}")

    # Industrial breakdown
    header(mp, 3, 6, ["Industrial Type", "Area (sqm)", "Area (Ha)", "% of Industrial", "% of Overall"])
    ind_rows = list(range(4, 4 + len(S["ind"])))
    ind_total = ind_rows[-1] + 1 if ind_rows else 4
    for row, t in zip(ind_rows, S["ind"]):
        colored_label(mp.cell(row, 6, t), color_of(t))
        mp.cell(row, 7, _sumifs(AREA, (SUBZ, "Industrial"), (INDT, t), exact_values=S["exact_values"])).number_format = FMT_SQM
        mp.cell(row, 8, f"=G{row}/10000").number_format = FMT_HA
        mp.cell(row, 9, f"=G{row}/$G${ind_total}").number_format = FMT_PCT
        mp.cell(row, 10, f"=G{row}/$B${total_row}").number_format = FMT_PCT
    colored_label(mp.cell(ind_total, 6, "Industrial Total"), color_of("Industrial"), True)
    if ind_rows:
        mp.cell(ind_total, 7, f"=SUM(G{ind_rows[0]}:G{ind_rows[-1]})").number_format = FMT_SQM
    mp.cell(ind_total, 8, f"=G{ind_total}/10000").number_format = FMT_HA
    mp.cell(ind_total, 9, f"=IFERROR(G{ind_total}/$G${ind_total},0)").number_format = FMT_PCT
    mp.cell(ind_total, 10, f"=G{ind_total}/$B${total_row}").number_format = FMT_PCT
    for row in range(4, ind_total + 1):
        for col in range(7, 11):
            mp.cell(row, col).border = BOX
            mp.cell(row, col).font = Font(bold=row == ind_total)

    # Population
    p0 = ind_total + 3
    header(mp, p0, 6, ["Population Type", "Population"])
    POPT, POP = rng(F_POPTYPE), rng(F_POP)
    prow = p0
    for prow, t in enumerate(S["pop"], start=p0 + 1):
        mp.cell(prow, 6, t).border = BOX
        c = mp.cell(prow, 7, _sumifs(POP, (POPT, t), exact_values=S["exact_values"]))
        c.number_format, c.border = FMT_SQM, BOX
    mp.cell(prow + 1, 6, "Grand Total").font = Font(bold=True)
    c = mp.cell(prow + 1, 7, f"=SUM(G{p0 + 1}:G{prow})" if prow > p0 else 0)
    c.number_format, c.font = FMT_SQM, Font(bold=True)

    for col, w in zip("ABCDEFGHIJ", [22, 14, 12, 9, 3, 30, 14, 12, 15, 13]):
        mp.column_dimensions[col].width = w

    # ---- Phasing --------------------------------------------------------
    ph = wb.create_sheet("Phasing")
    phases = phasing_data(rows, S)
    last_phase = next((p for p in reversed(phases) if p != "(No phase)"), "(No phase)")
    header(ph, 1, 1, [F_PHASE, F_SUBZ, "Area (sqm)", "Area (Ha)", "% of Site"])
    header(ph, 1, 8, ["Phase Summary", "Area (sqm)", "Area (Ha)", "% of Site"])
    r, sr = 2, 2
    tot_ref = f"'Overall MP'!$B${total_row}"
    adj_ref = f"'Overall MP'!$B${adj_row}"
    phase_totals = []
    for p, subs in phases.items():
        first = r
        rowmap = {}
        for s in subs:
            ph.cell(r, 1, p if r == first else None).font = Font(bold=True)
            colored_label(ph.cell(r, 2, s), color_of(s))
            f = _sumifs(AREA, (PHASE, p), (SUBZ, s), exact_values=S["exact_values"])
            if s == S["adjustment_label"] and p == last_phase:
                f += f"+{adj_ref}"
            ph.cell(r, 3, f).number_format = FMT_SQM
            ph.cell(r, 4, f"=C{r}/10000").number_format = FMT_HA
            ph.cell(r, 5, f"=C{r}/{tot_ref}").number_format = FMT_PCT
            rowmap[s] = r
            r += 1
        ph.cell(r, 1, f"{p} Total").font = Font(bold=True)
        for col, f in ((3, f"=SUM(C{first}:C{r - 1})"), (4, f"=C{r}/10000"), (5, f"=C{r}/{tot_ref}")):
            c = ph.cell(r, col, f)
            c.font, c.fill = Font(bold=True), fill(SUBTOTAL_GREY)
            c.number_format = [FMT_SQM, FMT_HA, FMT_PCT][col - 3]
        ph.cell(r, 1).fill = ph.cell(r, 2).fill = fill(SUBTOTAL_GREY)
        ptot = r
        phase_totals.append(f"C{ptot}")
        r += 2
        # summary block
        c = ph.cell(sr, 8, p.upper())
        c.font, c.fill = Font(bold=True), fill(SUBTOTAL_GREY)
        for col, f in ((9, f"=C{ptot}"), (10, f"=D{ptot}"), (11, f"=C{ptot}/{tot_ref}")):
            c = ph.cell(sr, col, f)
            c.font, c.fill = Font(bold=True), fill(SUBTOTAL_GREY)
            c.number_format = [FMT_SQM, FMT_HA, FMT_PCT][col - 9]
        g = f"C{rowmap['Green']}" if "Green" in rowmap else "0"
        rd = f"C{rowmap[ROAD]}" if ROAD in rowmap else "0"
        for k, (lab, f) in enumerate((("Green", f"={g}"), ("Parcel", f"=I{sr}-(I{sr + 1}+I{sr + 3})"), ("Road", f"={rd}")), 1):
            ph.cell(sr + k, 8, lab)
            ph.cell(sr + k, 9, f).number_format = FMT_SQM
            ph.cell(sr + k, 10, f"=I{sr + k}/10000").number_format = FMT_HA
            ph.cell(sr + k, 11, f"=I{sr + k}/{tot_ref}").number_format = FMT_PCT
        sr += 5
    ph.cell(r, 1, "Grand Total").font = Font(bold=True)
    c = ph.cell(r, 3, "=SUM(" + ",".join(phase_totals) + ")" if phase_totals else 0)
    c.number_format, c.font = FMT_SQM, Font(bold=True)
    c = ph.cell(r, 4, f"=C{r}/10000")
    c.number_format, c.font = FMT_HA, Font(bold=True)
    for col, w in zip("ABCDEFGHIJK", [14, 18, 14, 12, 10, 3, 3, 16, 14, 12, 10]):
        ph.column_dimensions[col].width = w
    ph.freeze_panes = "A2"

    # ---- Intensitas -----------------------------------------------------
    it = wb.create_sheet("Intensitas")
    cols = ["Type", "SUBZONA", "Parcel_ID", "Phase", "BCR (%)", "FAR", "Max Height",
            "GOSR (%)", "Area (sqm)", "Area (Ha)", "GFA (sqm)", "Max Footprint (sqm)", "Pop_Total"]
    header(it, 1, 1, cols)
    r = 2
    for t, parcels in groupby(intensity_rows(rows), key=lambda parcel: parcel["Type"]):
        t_first = r
        for s, subparcels in groupby(parcels, key=lambda parcel: parcel["SUBZONA"]):
            s_first = r
            for x in subparcels:
                it.cell(r, 1, t if r == t_first else None).font = Font(bold=True)
                if r == s_first:
                    colored_label(it.cell(r, 2, s), color_of(s))
                it.cell(r, 3, x["Parcel_ID"])
                it.cell(r, 4, x["Phase"])
                for col, field in enumerate(("BCR", "FAR", "MaxH", "GOSR"), start=5):
                    it.cell(r, col, x[field])
                it.cell(r, 9, x["Area"]).number_format = FMT_SQM
                it.cell(r, 10, f"=I{r}/10000").number_format = "0.0000"
                gfa = x["GFA"] if x["SourceGFA"] is not None else f'=IF(F{r}="","",F{r}*I{r})'
                it.cell(r, 11, gfa).number_format = FMT_SQM
                it.cell(r, 12, f'=IF(E{r}="","",E{r}/100*I{r})').number_format = FMT_SQM
                it.cell(r, 13, x["Pop"]).number_format = FMT_SQM
                r += 1
        it.cell(r, 1, f"{t} Total")
        for col, f in ((9, f"=SUM(I{t_first}:I{r - 1})"), (10, f"=I{r}/10000"),
                       (11, f"=SUM(K{t_first}:K{r - 1})"), (12, f"=SUM(L{t_first}:L{r - 1})"),
                       (13, f"=SUM(M{t_first}:M{r - 1})")):
            it.cell(r, col, f).number_format = FMT_SQM if col != 10 else FMT_HA
        for col in range(1, 14):
            it.cell(r, col).font = Font(bold=True)
            it.cell(r, col).fill = fill(SUBTOTAL_GREY)
        r += 2
    for col, w in zip("ABCDEFGHIJKLM", [14, 16, 11, 10, 9, 7, 11, 10, 13, 10, 13, 18, 11]):
        it.column_dimensions[col].width = w
    it.freeze_panes = "A2"


def data_checks(rows, S):
    out = [("Polygons read", len(rows)),
           ("Sum of Area_sqm in shapefile", round(S["shp_total"], 2)),
           ("Site total used for GRAND TOTAL", round(S["total"], 2)),
           (f"Adjustment to {S['adjustment_label']}", round(S["road_adj"], 2))]
    diffs = [(clean(r.get(F_PARCEL)) or clean(r.get("Layer")), num(r.get(F_AREA)), r["_geom_area"])
             for r in rows]
    bad = [f"{p}: attr {a:,.0f} vs geom {g:,.0f}" for p, a, g in diffs if abs(a - g) > max(1.0, 0.001 * g)]
    out.append(("Area_sqm differs from polygon area (>0.1%)", "; ".join(bad) or "OK"))
    no_type = [clean(r.get("Layer")) for r in rows if clean(r.get(F_TYPE)) is None]
    out.append((f"Records without {F_TYPE}", ", ".join(map(str, no_type)) or "OK"))
    no_sub = [clean(r.get("Layer")) for r in rows if not clean(r.get(F_SUBZ))]
    out.append(("Records without SUBZONA", ", ".join(map(str, no_sub)) or "OK"))
    no_ph = [clean(r.get(F_PARCEL)) or clean(r.get("Layer")) for r in rows if not clean(r.get(F_PHASE))]
    out.append(("Records without Phase", ", ".join(map(str, no_ph)) or "OK"))
    seen, dup = set(), set()
    for r in rows:
        p = clean(r.get(F_PARCEL))
        if p:
            (dup if p in seen else seen).add(p)
    out.append(("Duplicate Parcel_ID (areas are summed)", ", ".join(sorted(map(str, dup))) or "OK"))
    ind_no = [clean(r.get(F_PARCEL)) for r in rows
              if clean(r.get(F_SUBZ)) == "Industrial" and not clean(r.get(F_INDT))]
    out.append(("Industrial parcels without IND_TYPE", ", ".join(map(str, ind_no)) or "OK"))
    gfa_bad = []
    for r in rows:
        far, gfa, a = clean(r.get(F_FAR)), clean(r.get(F_GFA)), num(r.get(F_AREA))
        if far is not None and gfa is not None and abs(num(gfa) - num(far) * a) > max(10.0, 0.01 * num(far) * a):
            gfa_bad.append(f"{clean(r.get(F_PARCEL)) or clean(r.get('Layer'))}: {num(gfa):,.0f} vs {num(far) * a:,.0f}")
    out.append(("GFA_sqm differs from FAR x Area_sqm (>1%)", "; ".join(gfa_bad) or "OK"))
    return out


# --------------------------------------------------------------------------
# 4. POWERPOINT
# --------------------------------------------------------------------------
def fmt_int(v):
    s = f"{v:,.0f}"
    return s.replace(",", ".") if NUMBER_STYLE == "id" else s


def fmt_dec(v, d=2):
    s = f"{v:,.{d}f}"
    return s.translate(str.maketrans(",.", ".,")) if NUMBER_STYLE == "id" else s


def fmt_pct(v, d=1):
    return fmt_dec(v * 100, d) + "%"


def rgb(hex_):
    return RGBColor.from_string(hex_)


def set_cell_border(cell, sides, color="D9D9D9", width=Pt(0.75)):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for e in tcPr.findall(qn(tag)):
            tcPr.remove(e)
    for i, (tag, key) in enumerate((("a:lnL", "L"), ("a:lnR", "R"), ("a:lnT", "T"), ("a:lnB", "B"))):
        ln = etree.SubElement(tcPr, qn(tag), w=str(int(width)))
        if key in sides:
            sf = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(sf, qn("a:srgbClr"), val=sides[key] if isinstance(sides, dict) else color)
        else:
            etree.SubElement(ln, qn("a:noFill"))
        tcPr.remove(ln)
        tcPr.insert(i, ln)


def style_cell(cell, text, size=6, bold=False, fill_hex=None, color=None,
               align=PP_ALIGN.LEFT, indent=0, bottom_line=None):
    cell.text = ""
    tf = cell.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size, run.font.bold = Pt(size), bold
    if color is None:
        color = "FFFFFF" if fill_hex and is_dark(fill_hex) else "000000"
    run.font.color.rgb = rgb(color)
    # empty cells otherwise inherit an 18pt line height and inflate the row
    p._p.get_or_add_endParaRPr().set("sz", str(int(size * 100)))
    cell.margin_left = Emu(36000 + indent)
    cell.margin_right, cell.margin_top, cell.margin_bottom = Emu(36000), Emu(0), Emu(0)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    if fill_hex:
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(fill_hex)
    else:
        cell.fill.background()
    set_cell_border(cell, {"B": bottom_line} if bottom_line else {})


def new_table(slide, nrows, col_widths, left, top, row_h):
    gf = slide.shapes.add_table(nrows, len(col_widths), Emu(left), Emu(top),
                                Emu(sum(col_widths)), Emu(row_h * nrows))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
    sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # No Style, No Grid
    for i, w in enumerate(col_widths):
        tbl.columns[i].width = Emu(w)
    for r in tbl.rows:
        r.height = Emu(row_h)
    return gf, tbl


def full_plot_area(chart):
    """Make the plot fill the whole chart frame so stacked charts line up exactly."""
    pa = chart._chartSpace.find(".//" + qn("c:plotArea"))
    lay = pa.find(qn("c:layout"))
    if lay is None:
        lay = etree.Element(qn("c:layout"))
        pa.insert(0, lay)
    for ch in list(lay):
        lay.remove(ch)
    ml = etree.SubElement(lay, qn("c:manualLayout"))
    for tag, val in (("layoutTarget", "inner"), ("xMode", "edge"), ("yMode", "edge"),
                     ("x", "0"), ("y", "0"), ("w", "1"), ("h", "1")):
        etree.SubElement(ml, qn("c:" + tag), val=val)


def add_ring_chart(slide, kind, cats, vals, colors, cx, cy, diameter, hole=None, line="FFFFFF"):
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series("Area", vals)
    gf = slide.shapes.add_chart(kind, Emu(cx - diameter // 2), Emu(cy - diameter // 2),
                                Emu(diameter), Emu(diameter), cd)
    ch = gf.chart
    ch.has_title = False
    ch.has_legend = False
    full_plot_area(ch)
    plot = ch.plots[0]
    plot.vary_by_categories = True
    if hole is not None:
        hs = ch._chartSpace.find(".//" + qn("c:holeSize"))
        if hs is None:
            dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
            hs = etree.SubElement(dn, qn("c:holeSize"))
        hs.set("val", str(max(10, min(90, int(round(hole))))))
    for i, pt in enumerate(plot.series[0].points):
        if colors[i] is None:
            pt.format.fill.background()
            pt.format.line.fill.background()
            continue
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = rgb(colors[i])
        # white separators, but outline white slices (Road) so they stay visible
        pt.format.line.color.rgb = rgb("BFBFBF" if colors[i].upper() == "FFFFFF" else line)
        pt.format.line.width = Pt(0.75)
    return gf


def polar(cx, cy, r, frac):
    a = frac * 2 * math.pi
    return cx + r * math.sin(a), cy - r * math.cos(a)


_ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}


def add_text(slide, x, y, w, h, text, size=7, bold=False, align="l", color="000000", anchor="m"):
    tb = slide.shapes.add_textbox(Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.TOP if anchor == "t" else MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)
    for k, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = _ALIGN[align]
        r = p.add_run()
        r.text = line
        r.font.size, r.font.bold = Pt(size), bold if k == 0 else False
        r.font.color.rgb = rgb(color)
    return tb


# ---- slide scene --------------------------------------------------------
# Each slide is described as a list of simple items in EMU (914400 per inch).
# write_pptx() turns them into PowerPoint shapes; lup_widget.py paints the same
# items on screen, so the preview always matches the exported file.
#   text  : x y w h text size bold color align(l/c/r) anchor(t/m)   first line bold
#   table : left top widths rows=[{h, cells=[cell|None]}]   None = covered by span
#           cell = {text size bold fill color align indent bline span}
#   chart : kind(pie/doughnut) cats vals colors(None = hidden) cx cy d hole(%)
#   line  : x0 y0 x1 y1 color w(pt)
#   rect  : x y w h color w_pt dash
SLIDE_W, SLIDE_H = 9144000, 6858000


def T_(x, y, w, h, text, size=7, bold=False, color="000000", align="l", anchor="m"):
    return dict(t="text", x=x, y=y, w=w, h=h, text=text, size=size, bold=bold,
                color=color, align=align, anchor=anchor)


def C_(text="", size=6, bold=False, fill=None, color=None, align="l", indent=0, bline=None, span=1):
    if color is None:
        color = "FFFFFF" if fill and is_dark(fill) else "000000"
    return dict(text=text, size=size, bold=bold, fill=fill, color=color, align=align,
                indent=indent, bline=bline, span=span)


def slice_labels(vals, labels, colors, cx, cy, diameter, kind, hole=None, size=7):
    """Text items centred in each labelled slice (pie: 60% radius, ring: mid-ring)."""
    out, tot, cum = [], float(sum(vals)), 0.0
    r_lab = diameter / 2 * (0.6 if kind == "pie" else (1 + (hole or 50) / 100) / 2)
    for i, v in enumerate(vals):
        if labels[i] and colors[i]:
            x, y = polar(cx, cy, r_lab, (cum + v / 2) / tot)
            w, h = Pt(size * 6), Pt(size * 2.6)
            out.append(T_(x - w / 2, y - h / 2, w, h, labels[i], size, True,
                          "FFFFFF" if is_dark(colors[i]) else "000000", "c"))
        cum += v
    return out


def callouts(items, cx, cy, r_out, size=8):
    """items: (label, mid_frac) -> leader lines + labels outside the ring."""
    lab_h = Pt(size * 1.6)
    placed, out = [], []
    for label, frac in sorted(items, key=lambda t: t[1]):
        x0, y0 = polar(cx, cy, r_out, frac)
        x1, y1 = polar(cx, cy, r_out * 1.18, frac)
        right = x1 >= cx
        for py in placed:  # avoid overlaps
            if abs(py[0] - y1) < lab_h and py[1] == right:
                y1 = py[0] + lab_h * (1 if (frac % 1) < 0.5 else -1)
        placed.append((y1, right))
        out.append(dict(t="line", x0=x0, y0=y0, x1=x1, y1=y1, color="000000", w=0.75))
        w = Pt(size * 0.62 * max(len(s) for s in label.split("\n")) + 6)
        tx = x1 + Pt(2) if right else x1 - w - Pt(2)
        out.append(T_(tx, y1 - lab_h / 2, w, lab_h, label, size, True, "000000",
                      "l" if right else "r"))
    return out


def slide_groups(S):
    if "groups" in S:
        return S["groups"]
    return {SALEABLE: S["sale"], NON_SALEABLE: S["nons"]}


def title_item(title):
    item = T_(345591, 365000, 8250000, 850000, title, 30, False, "000000", "l", "t")
    item["slide_title"] = True
    return item


def program_table(S, detail=False):
    groups = slide_groups(S)
    by_group = S.get("ind_by_group", {SALEABLE: S["ind"]})
    headers = ["Land use", "Area (sqm)", "Area (ha)", "% of site"]
    widths = [1750000, 900000, 710000, 680000]
    if detail:
        headers.append("% of industry")
        widths.append(850000)
    rows = [[C_(t, 8, True, "000000", align="l" if i == 0 else "r")
             for i, t in enumerate(headers)]]
    total = S["total"]
    industrial = sum(S["ind"].values())

    def add(label, area, fill, subtotal=False, subtype=False):
        cells = [C_(label, 8, subtotal, fill, indent=110000 if subtype else 0)]
        values = [fmt_int(area), fmt_dec(area / 1e4), fmt_pct(area / total) if total else ""]
        if detail:
            values.append(fmt_pct(area / industrial) if subtype and industrial else "")
        cells.extend(C_(v, 8, subtotal, fill if subtotal else None, align="r", bline="D9D9D9")
                     for v in values)
        rows.append(cells)

    for group, subzones in groups.items():
        fill = GROUP_COLORS[group] if group in GROUP_COLORS else color_of(group)
        add(group, sum(subzones.values()), fill, subtotal=True)
        for name, value in subzones.items():
            add(name, value, color_of(name))
            if detail and name == "Industrial":
                for subtype, area in by_group.get(group, {}).items():
                    add(subtype, area, color_of(subtype), subtype=True)
    add("Grand total", total, "000000", subtotal=True)
    top = 1430000
    h = min(225000, (SLIDE_H - top - 260000) // len(rows))
    font = min(8, max(1, h / 17000))
    for cells in rows:
        for cell, width in zip(cells, widths):
            usable = width - 72000 - cell["indent"]
            cell["size"] = min(font, max(1, usable / (max(1, len(cell["text"])) * 8000)))
    return dict(t="table", left=345591, top=top, widths=widths,
                rows=[dict(h=h, cells=cells) for cells in rows])


def scene_summary(S, title="Land Use Summary"):
    items = [title_item(title), program_table(S)]
    groups = slide_groups(S)
    # Preserve parent-child order so the outer ring aligns with its inner slices.
    slices = [(group, name, area) for group, values in groups.items()
              for name, area in values.items() if area > 0]
    if slices:
        cats = [name for _, name, _ in slices]
        vals = [area for _, _, area in slices]
        cols = [color_of(c) for c in cats]
        totals = {}
        for group, _, area in slices:
            totals[group] = totals.get(group, 0) + area
        cx, cy, diameter = 6700000, 3100000, 3050000
        items.append(dict(t="chart", kind="doughnut", cats=list(totals), vals=list(totals.values()),
                          colors=[GROUP_COLORS[g] if g in GROUP_COLORS else color_of(g) for g in totals],
                          cx=cx, cy=cy, d=diameter, hole=76))
        inner = int(diameter * 0.76)
        items.append(dict(t="chart", kind="pie", cats=cats, vals=vals, colors=cols,
                          cx=cx, cy=cy, d=inner, hole=None))
        total = sum(vals)
        labels = [f"{SHORT.get(c, c)}\n{fmt_pct(v / total)}" if v / total >= 0.10 else None
                  for c, v in zip(cats, vals)]
        items += slice_labels(vals, labels, cols, cx, cy, inner, "pie", size=7)
    return dict(title=title, items=items)


def industrial_context_chart(S, cx, cy, diameter):
    """Show site land uses, with an outer arc splitting the industrial slice."""
    areas = defaultdict(float)
    for subzones in slide_groups(S).values():
        for use, value in subzones.items():
            areas[use] += value
    cats = ordered([use for use, value in areas.items() if value > 0], CHART_ORDER)
    if not cats:
        return []
    vals = [areas[use] for use in cats]
    total = sum(vals)
    colors = [color_of(use) for use in cats]
    items = []
    inner = int(diameter * 0.69)
    if "Industrial" in cats:
        i = cats.index("Industrial")
        types = [key for key, value in S["ind"].items() if value > 0]
        if types:
            ring = [sum(vals[:i])] + [S["ind"][key] for key in types] + [sum(vals[i + 1:])]
            inks = [None] + [color_of(key) for key in types] + [None]
            items.append(dict(t="chart", kind="doughnut", cats=["_before", *types, "_after"],
                              vals=ring, colors=inks, cx=cx, cy=cy, d=diameter, hole=69))
            labels = [None] + [
                f"{SHORT.get(key, key)}\n{fmt_pct(S['ind'][key] / total)}"
                if S["ind"][key] / total >= 0.06 else None for key in types
            ] + [None]
            items += slice_labels(ring, labels, inks, cx, cy, diameter, "doughnut", 69, size=6)
    items.append(dict(t="chart", kind="pie", cats=cats, vals=vals, colors=colors,
                      cx=cx, cy=cy, d=inner, hole=None))
    labels = [f"{SHORT.get(use, use)}\n{fmt_pct(value / total)}" if value / total >= 0.10 else None
              for use, value in zip(cats, vals)]
    items += slice_labels(vals, labels, colors, cx, cy, inner, "pie", size=6)
    return items


def scene_industrial(S, title="Land Use Program & Industrial Breakdown"):
    items = [title_item(title), program_table(S, detail=True)]
    cats = [name for name, value in S["ind"].items() if value > 0]
    cx, cy, diameter = 7150000, 2630000, 2200000
    items.append(T_(cx - 1750000, 1230000, 3500000, 280000,
                    "Share of industrial area", 12, True, align="c"))
    if cats:
        items.append(dict(t="chart", kind="pie", cats=cats, vals=[S["ind"][c] for c in cats],
                          colors=[color_of(c) for c in cats], cx=cx, cy=cy, d=diameter,
                          hole=None, percentage_labels=True))
    else:
        items.append(T_(cx - diameter // 2, 1980000, diameter, 280000,
                        "No industrial area", 10, align="c"))
    context = industrial_context_chart(S, cx, 5400000, 2460000)
    if context:
        items.append(T_(cx - 1750000, 3830000, 3500000, 280000,
                        "Land use and industrial share of site", 11, True, align="c"))
        items.extend(context)
    return dict(title=title, items=items)


def build_slides(S):
    return [scene_summary(S), scene_industrial(S)]


def render_slide_pptx(prs, layout, scene):
    s = prs.slides.add_slide(layout)
    for ph in list(s.placeholders):
        ph._element.getparent().remove(ph._element)
    for it in scene["items"]:
        k = it["t"]
        if k == "text":
            add_text(s, it["x"], it["y"], it["w"], it["h"], it["text"], it["size"], it["bold"],
                     it["align"], it["color"], it["anchor"])
        elif k == "table":
            rows = it["rows"]
            gf, tbl = new_table(s, len(rows), it["widths"], it["left"], it["top"], rows[0]["h"])
            for i, row in enumerate(rows):
                tbl.rows[i].height = Emu(row["h"])
                cells = list(tbl.rows[i].cells)
                for j, c in enumerate(row["cells"]):
                    if c is None:
                        continue
                    if c["span"] > 1:
                        cells[j].merge(cells[j + c["span"] - 1])
                    style_cell(cells[j], c["text"], c["size"], c["bold"], c["fill"], c["color"],
                               _ALIGN[c["align"]], c["indent"], c["bline"])
        elif k == "chart":
            kind = XL_CHART_TYPE.PIE if it["kind"] == "pie" else XL_CHART_TYPE.DOUGHNUT
            frame = add_ring_chart(s, kind, it["cats"], it["vals"], it["colors"], it["cx"],
                                   it["cy"], it["d"], it["hole"])
            if it.get("percentage_labels"):
                plot = frame.chart.plots[0]
                plot.has_data_labels = True
                labels = plot.data_labels
                labels.show_percentage = True
                labels.show_value = False
                labels.position = XL_LABEL_POSITION.CENTER
                labels.number_format = "0.0%"
                labels.font.size = Pt(8)
        elif k == "line":
            ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(int(it["x0"])), Emu(int(it["y0"])),
                                        Emu(int(it["x1"])), Emu(int(it["y1"])))
            ln.line.color.rgb = rgb(it["color"])
            ln.line.width = Pt(it["w"])
        elif k == "rect":
            box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(int(it["x"])), Emu(int(it["y"])),
                                     Emu(int(it["w"])), Emu(int(it["h"])))
            box.fill.background()
            box.line.color.rgb = rgb(it["color"])
            box.line.width = Pt(it["w_pt"])
            if it["dash"]:
                box.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            box.shadow.inherit = False
    return s


def blank_deck(template):
    if template and os.path.exists(template):
        prs = Presentation(template)
        layout = (prs.slides[0].slide_layout if len(prs.slides)
                  else prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)])
        sld_ids = prs.slides._sldIdLst
        for sld in list(sld_ids):
            prs.part.drop_rel(sld.rId)
            sld_ids.remove(sld)
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Emu(9144000), Emu(6858000)
        layout = prs.slide_layouts[6]
    return prs, layout


def write_pptx(path, S, template, slides=None):
    prs, layout = blank_deck(template)
    for scene in slides or build_slides(S):
        render_slide_pptx(prs, layout, scene)
    prs.save(path)


# --------------------------------------------------------------------------
def summary_lines(S):
    T = S["total"]
    out = ["Land use                Area (sqm)   Area (Ha)      %"]
    for grp, d in S["groups"].items():
        g = sum(d.values())
        out.append(f"{grp:<22}{g:>12,.0f}{g / 1e4:>12,.2f}{(g / T if T else 0):>8.1%}")
        out += [f"  {k:<20}{v:>12,.0f}{v / 1e4:>12,.2f}{(v / T if T else 0):>8.1%}" for k, v in d.items()]
    out.append(f"{'GRAND TOTAL':<22}{T:>12,.0f}{T / 1e4:>12,.2f}{1:>8.1%}")
    return out


def make_colors(fields, rows, field=None, priority=None, library=None, layer_scheme=None, lib_dir=None):
    """Colour scheme for the outputs (see lup_colors). Arguments override lup_colours.json."""
    import lup_colors as LC
    cfg = LC.load_config(lib_dir or HERE)
    if priority:
        cfg["priority"] = priority
    if library:
        cfg["library"] = library
    lib = LC.load_library(LC.library_path(cfg, lib_dir or HERE))
    return LC.build(rows, fields, field or cfg.get("field") or F_SUBZ, cfg, lib, layer_scheme,
                    BASE_COLORS, F_SUBZ, F_AREA)


def run(fields, rows, xlsx, pptx, site_total=SITE_TOTAL_SQM, template=DEFAULT_TEMPLATE,
        number_style=None, log=print, colors=None, pivots=True):
    """Core pipeline, shared by the command line, the QGIS Processing tool and the window.

    fields: attribute names in source order.
    rows:   one dict per polygon (field -> value) plus "_geom_area" (sqm).
    colors: result of make_colors() / lup_colors.build(); None = from lup_colours.json.
    Either output path may be None to skip it. Returns (summary, checks).
    """
    global NUMBER_STYLE
    if number_style:
        NUMBER_STYLE = number_style
    site_total = site_total or None
    missing = [f for f in (F_TYPE, F_SUBZ, F_AREA) if f not in fields]
    if missing:
        raise ValueError("Layer is missing required field(s): " + ", ".join(missing))
    if colors is None:
        colors = make_colors(fields, rows)
    set_palette(colors["groups"])
    log(f"Colours: field '{colors['field']}', {len(colors['scheme'])} categories")
    for f in (F_INDT, F_PHASE, F_PARCEL, F_POP, F_POPTYPE):
        if f not in fields:  # optional fields: add empty so the sheets still build
            fields = fields + [f]
    S = summarise(rows, site_total)
    log(f"{len(rows)} polygons, {S['shp_total']:,.2f} sqm in data, grand total "
        f"{S['total']:,.0f} sqm ({S['adjustment_label']}: {S['road_adj']:+,.2f})")
    issues = []
    for path, label, app, write in (
            (xlsx, "Excel", "Excel", lambda p: write_excel(p, fields, rows, S, site_total, colors, pivots, log)),
            (pptx, "PowerPoint", "PowerPoint", lambda p: write_pptx(p, S, template))):
        if not path:
            continue
        log(f"Writing {label}: {path}")
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        try:
            res = write(path)
        except PermissionError:
            raise RuntimeError(f"Cannot write {path} - close it in {app} and run again.")
        if label == "Excel":
            issues = res
    for k, v in issues[4:]:
        if v != "OK":
            log(f"CHECK  {k}: {v}")
    return S, issues


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--shp", default=DEFAULT_SHP, help="land use shapefile (.shp)")
    ap.add_argument("--out", default=DEFAULT_OUT, help="output folder")
    ap.add_argument("--template", default=DEFAULT_TEMPLATE, help="PowerPoint template (optional)")
    ap.add_argument("--site-total", type=float, default=SITE_TOTAL_SQM,
                    help="site area in sqm for GRAND TOTAL (0 = sum of shapefile)")
    ap.add_argument("--name", default=None, help="base name for outputs (default: shapefile name)")
    ap.add_argument("--color-field", default=None, help="field the colours are keyed on (default from lup_colours.json)")
    ap.add_argument("--priority", choices=["layer", "library", "palette"], default=None,
                    help="colour source order (default from lup_colours.json)")
    ap.add_argument("--library", default=None, help="colour library workbook (RDTR colour code)")
    ap.add_argument("--no-pivots", action="store_true", help="formula sheets instead of Excel pivot tables")
    a = ap.parse_args()

    site_total = a.site_total or None
    os.makedirs(a.out, exist_ok=True)
    base = a.name or os.path.splitext(os.path.basename(a.shp))[0]
    xlsx = os.path.join(a.out, f"{base}_LUP_Database.xlsx")
    pptx = os.path.join(a.out, f"{base}_LUP_Tables.pptx")

    print(f"Reading {a.shp}")
    fields, rows = read_shapefile(a.shp)
    try:
        colors = make_colors(fields, rows, a.color_field, a.priority, a.library)
        S, _ = run(fields, rows, xlsx, pptx, site_total, a.template,
                   log=lambda m: print("      " + m), colors=colors, pivots=not a.no_pivots)
    except (RuntimeError, ValueError) as e:
        sys.exit("      " + str(e))
    print()
    for line in summary_lines(S):
        print("      " + line)
    print("\nDone.")


if __name__ == "__main__":
    main()
