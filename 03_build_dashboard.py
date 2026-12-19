"""Builds dashboard/Pune_Real_Estate_Dashboard.xlsx (formula-driven, dropdown filters)."""
import sys, json, pandas as pd
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.chart.title import Title
from openpyxl.chart.text import Text, RichText
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, RegularTextRun, Font as DFont
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L

ROOT = Path(__file__).resolve().parent.parent
PREVIEW = "--preview" in sys.argv
df = pd.read_csv(ROOT / "data/cleaned/pune_housing_cleaned.csv")
log = json.load(open(ROOT / "data/cleaned/cleaning_log.json"))
n = len(df) + 1

NAVY, TEAL, MID, LIGHT, ORANGE, GREY = "0B3C49", "1F7A8C", "BFDBF7", "EAF4F8", "E07A1F", "F2F2F2"
F = "Arial"
def font(**k): return Font(name=F, **k)
fill = lambda c: PatternFill("solid", fgColor=c)
thin = Side(style="thin", color="BFBFBF")

wb = Workbook()
ds, pv, ins, cl, dt = (wb.active, wb.create_sheet("Pivots"), wb.create_sheet("Insights"),
                       wb.create_sheet("Cleaning_Log"), wb.create_sheet("Data"))
ds.title = "Dashboard"

# ---------------- Data sheet ----------------
cols = ["Listing_ID", "Locality", "Property_Type", "BHK_Label", "BHK", "Area_sqft", "Price_Lakh",
        "Price_per_sqft", "Possession", "Area_Group", "Budget_Band"]
dt.append(cols)
for r, row in enumerate(df.itertuples(index=False), start=2):
    vals = list(row)
    vals[7] = f"=ROUND(G{r}*100000/F{r},0)"      # price per sqft as a live formula
    dt.append(vals)
for c in range(1, 12):
    h = dt.cell(1, c); h.font = font(bold=True, color="FFFFFF"); h.fill = fill(NAVY)
    h.alignment = Alignment(horizontal="center")
    dt.column_dimensions[L(c)].width = 17
dt.freeze_panes = "A2"; dt.auto_filter.ref = f"A1:K{n}"
for r in range(2, n + 1):
    dt.cell(r, 6).number_format = "#,##0"; dt.cell(r, 7).number_format = "#,##0.0"; dt.cell(r, 8).number_format = "#,##0"
R = lambda c: f"Data!${c}$2:${c}${n}"
LOCC, TYP, BLB, BHK, AREA, PR, PPS, POS, AG, BB = (R(c) for c in "BCDEFGHIJK")

# ---------------- Pivots ----------------
pv.sheet_view.showGridLines = False
pv["A1"] = "Pivot / Calculation Sheet (all formulas read the Data sheet and react to Dashboard dropdowns)"
pv["A1"].font = font(bold=True, size=14, color=NAVY)
pv["A3"] = "Filter criteria (\"*\" = All)"; pv["A3"].font = font(bold=True)
for i, (lab, ref) in enumerate([("BHK", "Dashboard!$B$4"), ("Property type", "Dashboard!$G$4"), ("Possession", "Dashboard!$M$4")]):
    pv.cell(4 + i, 1, lab).font = font()
    pv.cell(4 + i, 2, f'=IF({ref}="All","*",{ref})').font = font(color="008000")
CB, CT, CP = "$B$4", "$B$5", "$B$6"

def hdr(row, col, labels):
    for j, t in enumerate(labels):
        c = pv.cell(row, col + j, t); c.font = font(bold=True, color="FFFFFF"); c.fill = fill(TEAL)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
def title(cell, t): pv[cell] = t; pv[cell].font = font(bold=True, size=11, color=NAVY)

locs = (df.groupby("Locality")["Price_Lakh"].mean().sort_values(ascending=False).index.tolist())
NL = len(locs); r0, r1 = 10, 9 + NL
title("A8", "1. Locality summary (respects all 3 filters)")
hdr(9, 1, ["Locality", "Listings", "Avg Price (₹ Lakh)", "Avg ₹/sqft", "Sort key"])
for i, loc in enumerate(locs):
    r = r0 + i
    pv.cell(r, 1, loc)
    pv.cell(r, 2, f"=COUNTIFS({LOCC},A{r},{BLB},{CB},{TYP},{CT},{POS},{CP})")
    pv.cell(r, 3, f"=IFERROR(AVERAGEIFS({PR},{LOCC},A{r},{BLB},{CB},{TYP},{CT},{POS},{CP}),0)").number_format = "#,##0.0"
    pv.cell(r, 4, f"=IFERROR(AVERAGEIFS({PPS},{LOCC},A{r},{BLB},{CB},{TYP},{CT},{POS},{CP}),0)").number_format = "#,##0"
    pv.cell(r, 5, f"=C{r}+ROW()/1000000").font = font(color="808080")
title("G8", "2. Top 15 localities by average price (auto-ranked)")
hdr(9, 7, ["Rank", "Locality", "Avg Price (₹ Lakh)", "Avg ₹/sqft"])
KEY = f"$E${r0}:$E${r1}"
for k in range(1, 16):
    r = 9 + k; pv.cell(r, 7, k)
    m = f"MATCH(LARGE({KEY},G{r}),{KEY},0)"
    pv.cell(r, 8, f"=INDEX($A${r0}:$A${r1},{m})")
    pv.cell(r, 9, f"=INDEX($C${r0}:$C${r1},{m})").number_format = "#,##0.0"
    pv.cell(r, 10, f"=INDEX($D${r0}:$D${r1},{m})").number_format = "#,##0"

title("G27", "3. Average price by BHK (type & possession filters only)")
hdr(28, 7, ["BHK", "Listings", "Avg Price (₹ Lakh)", "Avg ₹/sqft"])
for i in range(4):
    r = 29 + i; pv.cell(r, 7, f"{i+1} BHK")
    pv.cell(r, 8, f"=COUNTIFS({BLB},G{r},{TYP},{CT},{POS},{CP})")
    pv.cell(r, 9, f"=IFERROR(AVERAGEIFS({PR},{BLB},G{r},{TYP},{CT},{POS},{CP}),0)").number_format = "#,##0.0"
    pv.cell(r, 10, f"=IFERROR(AVERAGEIFS({PPS},{BLB},G{r},{TYP},{CT},{POS},{CP}),0)").number_format = "#,##0"
title("G35", "4. Possession status (BHK & type filters only)")
hdr(36, 7, ["Possession", "Listings", "Avg Price (₹ Lakh)", "Avg ₹/sqft"])
for i, p in enumerate(["Ready to Move", "Under Construction"]):
    r = 37 + i; pv.cell(r, 7, p)
    pv.cell(r, 8, f"=COUNTIFS({POS},G{r},{BLB},{CB},{TYP},{CT})")
    pv.cell(r, 9, f"=IFERROR(AVERAGEIFS({PR},{POS},G{r},{BLB},{CB},{TYP},{CT}),0)").number_format = "#,##0.0"
    pv.cell(r, 10, f"=IFERROR(AVERAGEIFS({PPS},{POS},G{r},{BLB},{CB},{TYP},{CT}),0)").number_format = "#,##0"

title("A36", "5. Price per sqft by area group (all filters)")
hdr(37, 1, ["Area group (sqft)", "Listings", "Avg ₹/sqft", "Avg Price (₹ Lakh)"])
for i, g in enumerate(["Below 600", "600-900", "900-1200", "1200-1600", "1600-2200", "Above 2200"]):
    r = 38 + i; pv.cell(r, 1, g)
    pv.cell(r, 2, f"=COUNTIFS({AG},A{r},{BLB},{CB},{TYP},{CT},{POS},{CP})")
    pv.cell(r, 3, f"=IFERROR(AVERAGEIFS({PPS},{AG},A{r},{BLB},{CB},{TYP},{CT},{POS},{CP}),0)").number_format = "#,##0"
    pv.cell(r, 4, f"=IFERROR(AVERAGEIFS({PR},{AG},A{r},{BLB},{CB},{TYP},{CT},{POS},{CP}),0)").number_format = "#,##0.0"
title("A46", "6. Listings by budget band (all filters)")
hdr(47, 1, ["Budget band", "Listings", "Share of listings"])
for i, g in enumerate(["Under 50L", "50L-75L", "75L-1Cr", "1Cr-1.5Cr", "1.5Cr-2.5Cr", "Above 2.5Cr"]):
    r = 48 + i; pv.cell(r, 1, g)
    pv.cell(r, 2, f"=COUNTIFS({BB},A{r},{BLB},{CB},{TYP},{CT},{POS},{CP})")
    pv.cell(r, 3, f"=IFERROR(B{r}/SUM($B$48:$B$53),0)").number_format = "0.0%"

title("G42", "7. Is a 3 BHK worth more than a 2 BHK? (unfiltered, by locality)")
hdr(43, 7, ["Locality", "Avg 2 BHK (₹ Lakh)", "Avg 3 BHK (₹ Lakh)", "3 BHK premium"])
for i, loc in enumerate(locs):
    r = 44 + i; pv.cell(r, 7, loc)
    pv.cell(r, 8, f'=IFERROR(AVERAGEIFS({PR},{LOCC},G{r},{BHK},2),"n/a")').number_format = "#,##0.0"
    pv.cell(r, 9, f'=IFERROR(AVERAGEIFS({PR},{LOCC},G{r},{BHK},3),"n/a")').number_format = "#,##0.0"
    pv.cell(r, 10, f'=IFERROR(I{r}/H{r}-1,"n/a")').number_format = "0%"
from copy import copy
for row in pv.iter_rows(min_row=3, max_row=80, max_col=10):
    for c in row:
        f = copy(c.font); f.name = F; f.size = f.size if (f.size and f.size != 11) else 10; c.font = f
for c, w in zip("ABCDEFGHIJ", [20, 12, 16, 14, 11, 3, 18, 20, 20, 14]): pv.column_dimensions[c].width = w
pv.row_dimensions[9].height = 30; pv.row_dimensions[28].height = 30; pv.row_dimensions[43].height = 30

# ---------------- Insights (computed from the full cleaned dataset) ----------------
pps = df.groupby("Locality")["Price_per_sqft"].mean().sort_values(ascending=False)
ready = df[df.Possession == "Ready to Move"]["Price_per_sqft"].mean(); uc = df[df.Possession == "Under Construction"]["Price_per_sqft"].mean()
m = df.pivot_table(index="Locality", columns="BHK", values="Price_Lakh", aggfunc="mean")
prem = (m[3] / m[2] - 1).dropna(); all_higher = int((prem > 0).sum())
tp = df.groupby("Property_Type")["Price_per_sqft"].mean()
ag = df.groupby("Area_Group")["Price_per_sqft"].mean()
under1cr = (df.Price_Lakh < 100).mean()
cheap_hub = df[df.Locality.isin(["Wakad", "Hinjewadi", "Kharadi", "Baner", "Hadapsar"])].groupby("Locality")["Price_per_sqft"].mean().sort_values()
insights = [
 f"Premium belt: {pps.index[0]} (₹{pps.iloc[0]:,.0f}/sqft) and {pps.index[1]} (₹{pps.iloc[1]:,.0f}/sqft) are the priciest localities; {pps.index[-1]} is the most affordable at ₹{pps.iloc[-1]:,.0f}/sqft, a {pps.iloc[0]/pps.iloc[-1]:.1f}x gap.",
 f"IT-corridor value: among the big IT hubs, {cheap_hub.index[0]} (₹{cheap_hub.iloc[0]:,.0f}/sqft) is far cheaper than {cheap_hub.index[-1]} (₹{cheap_hub.iloc[-1]:,.0f}/sqft), a candidate for best value near jobs.",
 f"A 3 BHK costs more than a 2 BHK in {all_higher} of {len(prem)} localities, with a median premium of {prem.median():.0%}.",
 f"Under-construction homes average ₹{uc:,.0f}/sqft versus ₹{ready:,.0f}/sqft for ready-to-move, a {1-uc/ready:.1%} discount.",
 f"Price per sqft is lowest for mid-size homes ({ag.idxmin()} sqft at ₹{ag.min():,.0f}) and highest for luxury homes ({ag.idxmax()} sqft at ₹{ag.max():,.0f}); compact homes under 600 sqft also carry a premium (₹{ag['Below 600']:,.0f}).",
 f"Property type matters: penthouses average ₹{tp['Penthouse']:,.0f}/sqft versus ₹{tp['Apartment']:,.0f} for apartments; builder floors are cheapest at ₹{tp['Builder Floor']:,.0f}.",
 f"Market depth: {under1cr:.0%} of listings are priced under ₹1 Cr, so mid-budget supply dominates.",
]
recs = ["Buyers on a budget: compare the lowest ₹/sqft localities with metro/IT access before paying for the premium belt.",
        "Buyers who can wait: under-construction units give a measurable discount; weigh it against possession risk.",
        "Developers and marketers: price 3 BHK launches using the locality-specific premium table (Pivots, table 7), not one flat multiple.",
        "Next step: replace the simulated data with a live listings export and re-run scripts 02 and 03."]
ins.sheet_view.showGridLines = False
ins["A1"] = "Key Insights & Recommendations"; ins["A1"].font = font(bold=True, size=16, color=NAVY)
ins["A2"] = "Computed from the full cleaned dataset (no filters). Dataset is SIMULATED; see README."; ins["A2"].font = font(italic=True, color="C00000")
ins["A4"] = "Insights"; ins["A4"].font = font(bold=True, size=12, color=TEAL)
for i, t in enumerate(insights):
    c = ins.cell(5 + i, 1, f"{i+1}. {t}"); c.font = font(); c.alignment = Alignment(wrap_text=True, vertical="top")
    ins.row_dimensions[5 + i].height = 34
ins.cell(13, 1, "Recommendations").font = font(bold=True, size=12, color=TEAL)
for i, t in enumerate(recs):
    c = ins.cell(14 + i, 1, f"• {t}"); c.font = font(); c.alignment = Alignment(wrap_text=True, vertical="top"); ins.row_dimensions[14 + i].height = 30
ins.column_dimensions["A"].width = 130

# ---------------- Cleaning log ----------------
cl.sheet_view.showGridLines = False
cl["A1"] = "Data Cleaning Log"; cl["A1"].font = font(bold=True, size=16, color=NAVY)
rows = [("Step", "Result"), ("Raw rows loaded", log["raw_rows"]), ("Exact duplicate listings removed", log["duplicates_removed"]),
 ("Locality spellings/casing standardised (e.g. Hinjawadi → Hinjewadi)", log["locality_values_standardised"]),
 ("Possession missing → labelled 'Not Specified'", log["possession_missing_labelled_not_specified"]),
 ("Rows dropped: price, area or locality missing (not imputed)", log["rows_dropped_missing_price_area_or_locality"]),
 ("Outliers removed (area <250 or >6,000 sqft; ₹/sqft <2,500 or >35,000)", log["outliers_removed"]),
 ("Final clean rows", log["clean_rows"])]
for i, (a, b) in enumerate(rows):
    ca, cb = cl.cell(3 + i, 1, a), cl.cell(3 + i, 2, b)
    ca.font = font(bold=(i in (0, 7)), color="FFFFFF" if i == 0 else "000000"); cb.font = font(bold=(i in (0, 7)), color="FFFFFF" if i == 0 else "000000")
    cb.number_format = "#,##0"
    if i == 0: ca.fill = cb.fill = fill(NAVY)
other = ["Text → number: '1,200 sqft', '1200 Sq.ft' → 1200; '2BHK', '2 bhk' → '2 BHK' + numeric BHK.",
         "Price units: '1.25 Cr', 'Crore', 'Lac', 'Lakh', 'L' all converted to ₹ Lakh.",
         "Derived: Price_per_sqft = Price_Lakh × 100000 / Area_sqft (live formula on Data sheet); Area_Group and Budget_Band bins.",
         "Reproduce: run scripts/01, 02, 03 in order (see README)."]
for i, t in enumerate(other): cl.cell(13 + i, 1, t).font = font()
cl.column_dimensions["A"].width = 95; cl.column_dimensions["B"].width = 14

# ---------------- Dashboard ----------------
ds.sheet_view.showGridLines = False
for c in range(1, 25): ds.column_dimensions[L(c)].width = 8.5
ds.merge_cells("A1:X2"); ds["A1"] = "Pune Real Estate Price & Sales Analysis"
ds["A1"].font = font(bold=True, size=26, color="FFFFFF"); ds["A1"].fill = fill(NAVY)
ds["A1"].alignment = Alignment(horizontal="center", vertical="center")
ds.row_dimensions[1].height = 24; ds.row_dimensions[2].height = 24
ds.merge_cells("A3:X3"); ds["A3"] = "Dataset: simulated Pune listings (calibrated to approximate market ranges) | Choose filters in the yellow cells"
ds["A3"].font = font(italic=True, size=9, color="595959"); ds["A3"].alignment = Alignment(horizontal="center")

def dropdown(lab_rng, lab, dd_rng, options):
    ds.merge_cells(lab_rng); ds.merge_cells(dd_rng)
    a = ds[lab_rng.split(":")[0]]; a.value = lab; a.font = font(bold=True, color=NAVY); a.alignment = Alignment(horizontal="right")
    d = ds[dd_rng.split(":")[0]]; d.value = "All"; d.font = font(bold=True); d.fill = fill("FFF2CC")
    d.alignment = Alignment(horizontal="center"); d.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    v = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=False); ds.add_data_validation(v); v.add(d.coordinate)
ds["A4"] = "BHK:"; ds["A4"].font = font(bold=True, color=NAVY); ds["A4"].alignment = Alignment(horizontal="right")
ds.merge_cells("B4:C4"); d = ds["B4"]; d.value = "All"; d.font = font(bold=True); d.fill = fill("FFF2CC"); d.alignment = Alignment(horizontal="center")
v = DataValidation(type="list", formula1='"All,1 BHK,2 BHK,3 BHK,4 BHK"'); ds.add_data_validation(v); v.add("B4")
dropdown("E4:F4", "Property type:", "G4:I4", ["All", "Apartment", "Builder Floor", "Villa", "Penthouse"])
dropdown("K4:L4", "Possession:", "M4:O4", ["All", "Ready to Move", "Under Construction"])
# note: dropdown cells are B4, G4, M4 (Pivots reads exactly these)
ds.row_dimensions[4].height = 20

crit = f"{BLB},Pivots!$B$4,{TYP},Pivots!$B$5,{POS},Pivots!$B$6"
cards = [("A", "F", "Total Listings", f"=COUNTIFS({crit})", "#,##0"),
         ("G", "L", "Average Price", f"=IFERROR(AVERAGEIFS({PR},{crit}),0)", '"₹"#,##0.0" Lakh"'),
         ("M", "R", "Average Price per sqft", f"=IFERROR(AVERAGEIFS({PPS},{crit}),0)", '"₹"#,##0'),
         ("S", "X", "Priciest Locality", '=IF(Pivots!I10>0,Pivots!H10,"n/a")', "@")]
for a, b, lab, f, nf in cards:
    ds.merge_cells(f"{a}6:{b}6"); ds.merge_cells(f"{a}7:{b}8")
    c = ds[f"{a}6"]; c.value = lab; c.font = font(bold=True, size=12, color="FFFFFF"); c.fill = fill(TEAL); c.alignment = Alignment(horizontal="center")
    v = ds[f"{a}7"]; v.value = f; v.number_format = nf; v.font = font(bold=True, size=22, color=NAVY); v.fill = fill(LIGHT)
    v.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(ord(a) - 64, ord(b) - 64 + 1):
        for r in (6, 7, 8): ds.cell(r, col).fill = fill(TEAL if r == 6 else LIGHT)
ds.row_dimensions[6].height = 20

def mk_title(t):
    cp = CharacterProperties(sz=1200, b=True, solidFill=NAVY, latin=DFont(typeface=F))
    return Title(tx=Text(rich=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=t)])])), overlay=False)
def axis_title(t):
    cp = CharacterProperties(sz=900, b=False, solidFill="595959", latin=DFont(typeface=F))
    return Title(tx=Text(rich=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=t)])])), overlay=False)
def labels(s, fmt):
    s.dLbls = DataLabelList(); s.dLbls.showVal = True
    for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"): setattr(s.dLbls, a, False)
    s.dLbls.numFmt = fmt
def finish(ch, t, w=19.2, h=7.6):
    ch.title = mk_title(t); ch.roundedCorners = False; ch.width, ch.height = w, h
    if ch.legend is not None: ch.legend.overlay = False
    if hasattr(ch, "x_axis"):
        ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=None)
        ch.y_axis.majorGridlines.spPr.line.solidFill = "E0E0E0"

pvr = lambda c1, r1_, c2=None, r2=None: Reference(pv, min_col=c1, min_row=r1_, max_col=c2 or c1, max_row=r2 or r1_)
# 1 top localities
c1 = BarChart(); c1.type = "bar"; c1.add_data(pvr(9, 9, 9, 24), titles_from_data=True); c1.set_categories(pvr(8, 10, 8, 24))
c1.series[0].graphicalProperties.solidFill = NAVY; labels(c1.series[0], '"₹"#,##0.0" L"'); c1.legend = None; c1.gapWidth = 40
c1.x_axis.scaling.orientation = "maxMin"; c1.y_axis.title = axis_title("Average price (₹ Lakh)")
finish(c1, "Top 15 Localities by Average Price", h=9.4); ds.add_chart(c1, "A10")
# 2 price per sqft by area group (bar + line)
c2 = BarChart(); c2.add_data(pvr(3, 37, 3, 43), titles_from_data=True); c2.set_categories(pvr(1, 38, 1, 43))
c2.series[0].graphicalProperties.solidFill = TEAL; labels(c2.series[0], '"₹"#,##0'); c2.gapWidth = 50
c2.y_axis.title = axis_title("Avg ₹ per sqft"); c2.x_axis.title = axis_title("Home size (sqft)")
ln = LineChart(); ln.add_data(pvr(2, 37, 2, 43), titles_from_data=True)
ln.series[0].graphicalProperties.line.solidFill = ORANGE; ln.series[0].graphicalProperties.line.width = 28000
ln.series[0].marker.symbol = "circle"; ln.series[0].marker.graphicalProperties = GraphicalProperties(solidFill=ORANGE)
ln.series[0].smooth = False; c2.y_axis.scaling.min = 0; ln.y_axis.axId = 200; ln.y_axis.title = axis_title("Listings"); ln.y_axis.crosses = "max"; ln.y_axis.delete = False; ln.y_axis.majorGridlines = None
c2 += ln; c2.legend.position = "b"
finish(c2, "Price per sqft & Listings by Home Size", h=9.4); ds.add_chart(c2, "M10")
# 3 avg price by BHK
c3 = BarChart(); c3.add_data(pvr(9, 28, 9, 32), titles_from_data=True); c3.set_categories(pvr(7, 29, 7, 32))
c3.series[0].graphicalProperties.solidFill = TEAL; labels(c3.series[0], '"₹"#,##0.0" L"'); c3.legend = None; c3.gapWidth = 60
c3.y_axis.title = axis_title("Average price (₹ Lakh)")
finish(c3, "Average Price by BHK", h=7.4); ds.add_chart(c3, "A29")
# 4 possession donut
c4 = DoughnutChart(); c4.add_data(pvr(8, 36, 8, 38), titles_from_data=True); c4.set_categories(pvr(7, 37, 7, 38)); c4.holeSize = 58
for i, col in enumerate([NAVY, ORANGE]):
    p = DataPoint(idx=i); p.graphicalProperties.solidFill = col; c4.series[0].dPt.append(p)
c4.series[0].dLbls = DataLabelList(); c4.series[0].dLbls.showPercent = True
for a in ("showVal", "showSerName", "showCatName", "showLegendKey"): setattr(c4.series[0].dLbls, a, False)
c4.legend.position = "b"; finish(c4, "Ready to Move vs Under Construction", h=7.4); ds.add_chart(c4, "M29")
# 5 budget band
c5 = BarChart(); c5.add_data(pvr(2, 47, 2, 53), titles_from_data=True); c5.set_categories(pvr(1, 48, 1, 53))
c5.series[0].graphicalProperties.solidFill = ORANGE; labels(c5.series[0], "#,##0"); c5.legend = None; c5.gapWidth = 50
c5.y_axis.title = axis_title("Listings")
finish(c5, "Listings by Budget Band", h=7.4); ds.add_chart(c5, "A44")
# insights box
ds.merge_cells("M44:X44"); ds["M44"] = "Key Insights (full dataset)"; ds["M44"].font = font(bold=True, size=12, color="FFFFFF"); ds["M44"].fill = fill(NAVY)
ds.merge_cells("M45:X58"); ds["M45"] = "\n".join(f"• {t}" for t in insights[:5])
ds["M45"].font = font(size=10); ds["M45"].alignment = Alignment(wrap_text=True, vertical="top"); ds["M45"].fill = fill(LIGHT)

ds.page_setup.orientation = "landscape"; ds.page_setup.fitToWidth = 1; ds.page_setup.fitToHeight = 1
ds.sheet_properties.pageSetUpPr.fitToPage = True
ds.print_area = "A1:X59"
if PREVIEW:
    for s in (pv, ins, cl, dt): s.sheet_state = "hidden"
    wb.save("/home/claude/preview.xlsx")
else:
    out = ROOT / "dashboard/Pune_Real_Estate_Dashboard.xlsx"; wb.save(out); print("saved", out)
