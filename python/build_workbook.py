"""Build the Hotel Booking Demand Excel dashboard from data/raw/hotel_bookings.csv."""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "raw" / "hotel_bookings.csv"
OUT = ROOT / "excel" / "Hotel_Booking_Demand_Dashboard.xlsx"

WINE, WINE_T, SAND, SAND_T, INK, MUTE, PAPER, LINE = "7B2D3B", "F3E6E8", "C9A06A", "F6EFE3", "231F20", "4A4446", "FFFFFF", "D9CFC7"
FONT = "Aptos"
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August",
          "September", "October", "November", "December"]
BANDS = [(0, "0 to 7 days"), (8, "8 to 30 days"), (31, "1 to 3 months"),
         (91, "3 to 6 months"), (181, "6 to 12 months"), (366, "Over a year")]
COUNTRIES = [("PRT", "Portugal"), ("GBR", "United Kingdom"), ("FRA", "France"), ("ESP", "Spain"),
             ("DEU", "Germany"), ("ITA", "Italy"), ("IRL", "Ireland"), ("BEL", "Belgium"),
             ("BRA", "Brazil"), ("NLD", "Netherlands"), ("USA", "United States"), ("CHE", "Switzerland")]
SEGMENTS = ["Online TA", "Offline TA/TO", "Groups", "Direct", "Corporate", "Complementary", "Aviation"]
SEG_NAMES = {"Online TA": "Online travel agents", "Offline TA/TO": "Offline agents and tour operators",
             "Groups": "Groups", "Direct": "Direct", "Corporate": "Corporate",
             "Complementary": "Complimentary", "Aviation": "Aviation"}


def f(size=11, bold=False, color=INK, italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


# ---------- clean data ----------
raw = pd.read_csv(RAW)
d = raw[(raw.adults + raw.children.fillna(0) + raw.babies) > 0]
d = d[(d.adr >= 0) & (d.adr < 5000)].copy()
d["children"] = d.children.fillna(0).astype(int)
d["country"] = d.country.fillna("Unknown")
d["meal"] = d.meal.replace("Undefined", "SC")
d["month_no"] = d.arrival_date_month.map({m: i + 1 for i, m in enumerate(MONTHS)})
d["arrival_date"] = pd.to_datetime(dict(year=d.arrival_date_year, month=d.month_no, day=d.arrival_date_day_of_month))
d = d.sort_values(["arrival_date", "hotel"]).reset_index(drop=True)

wb = Workbook()
dash = wb.active
dash.title = "Dashboard"
an = wb.create_sheet("Analysis")
wi = wb.create_sheet("What If")
ds = wb.create_sheet("Bookings")
lk = wb.create_sheet("Lookups")
nt = wb.create_sheet("Notes")

# ---------- Bookings sheet (Excel table) ----------
cols = [("Hotel", "hotel"), ("Cancelled", "is_canceled"), ("Status", "reservation_status"),
        ("Lead Time (days)", "lead_time"), ("Lead Time Band", None), ("Arrival Date", "arrival_date"),
        ("Arrival Year", "arrival_date_year"), ("Arrival Month", "arrival_date_month"), ("Month No", "month_no"),
        ("Weekend Nights", "stays_in_weekend_nights"), ("Week Nights", "stays_in_week_nights"), ("Nights", None),
        ("Adults", "adults"), ("Children", "children"), ("Babies", "babies"), ("Meal", "meal"),
        ("Country", "country"), ("Market Segment", "market_segment"), ("Channel", "distribution_channel"),
        ("Repeat Guest", "is_repeated_guest"), ("Deposit Type", "deposit_type"), ("Customer Type", "customer_type"),
        ("Special Requests", "total_of_special_requests"), ("Average Daily Rate (EUR)", "adr"),
        ("Booking Value (EUR)", None)]
C = {name: L(i + 1) for i, (name, _) in enumerate(cols)}
ds.append([c[0] for c in cols])
N = len(d)
last = N + 1
vals = d[[c for _, c in cols if c]].itertuples(index=False)
for r, row in enumerate(vals, start=2):
    it = iter(row)
    out = []
    for name, src in cols:
        if src is None:
            if name == "Lead Time Band":
                out.append(f"=LOOKUP({C['Lead Time (days)']}{r},Lookups!$A$3:$B$8)")
            elif name == "Nights":
                out.append(f"={C['Weekend Nights']}{r}+{C['Week Nights']}{r}")
            else:
                out.append(f"={C['Average Daily Rate (EUR)']}{r}*{C['Nights']}{r}")
        else:
            v = next(it)
            out.append(v.to_pydatetime() if hasattr(v, "to_pydatetime") else v)
    ds.append(out)
tab = Table(displayName="Bookings", ref=f"A1:{L(len(cols))}{last}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
ds.add_table(tab)
ds.freeze_panes = "A2"
for i, (name, _) in enumerate(cols, 1):
    ds.column_dimensions[L(i)].width = max(11, len(name) + 3)
for r in range(2, last + 1):
    ds[f"{C['Arrival Date']}{r}"].number_format = "dd mmm yyyy"
    ds[f"{C['Average Daily Rate (EUR)']}{r}"].number_format = "#,##0.00"
    ds[f"{C['Booking Value (EUR)']}{r}"].number_format = "#,##0.00"
for cell in ds[1]:
    cell.font = f(11, True, PAPER)
    cell.fill = fill(WINE)


def col(name):
    return f"Bookings!${C[name]}$2:${C[name]}${last}"


H, CAN, LT, BAND, YR, MON = col("Hotel"), col("Cancelled"), col("Lead Time (days)"), col("Lead Time Band"), col("Arrival Year"), col("Arrival Month")
CTRY, SEG, REP, DEP, REQ, ADR, VAL, NIG = col("Country"), col("Market Segment"), col("Repeat Guest"), col("Deposit Type"), col("Special Requests"), col("Average Daily Rate (EUR)"), col("Booking Value (EUR)"), col("Nights")

# ---------- Lookups ----------
lk["A1"] = "Lead time bands (days booked before arrival)"
lk["A1"].font = f(12, True, WINE)
lk["A2"], lk["B2"] = "From day", "Band"
for i, (lo, nm) in enumerate(BANDS, start=3):
    lk[f"A{i}"], lk[f"B{i}"] = lo, nm
lk["D1"] = "Country codes"
lk["D1"].font = f(12, True, WINE)
lk["D2"], lk["E2"] = "Code", "Country"
for i, (cd, nm) in enumerate(COUNTRIES, start=3):
    lk[f"D{i}"], lk[f"E{i}"] = cd, nm
lk["G1"] = "Market segments"
lk["G1"].font = f(12, True, WINE)
lk["G2"], lk["H2"] = "Code", "Plain name"
for i, s in enumerate(SEGMENTS, start=3):
    lk[f"G{i}"], lk[f"H{i}"] = s, SEG_NAMES[s]
lk["J1"] = "Dropdown lists"
lk["J1"].font = f(12, True, WINE)
for i, v in enumerate(["All Hotels", "City Hotel", "Resort Hotel"], start=2):
    lk[f"J{i}"] = v
for i, v in enumerate(["All Years", "2015", "2016", "2017"], start=2):
    lk[f"K{i}"] = v
for c in ["A2", "B2", "D2", "E2", "G2", "H2"]:
    lk[c].font = f(11, True)
for c, w in zip("ABCDEFGHIJK", [10, 16, 3, 8, 18, 3, 14, 32, 3, 14, 12]):
    lk.column_dimensions[c].width = w

# dashboard filters are written in the layout section below

# criteria cells on Analysis
an["A1"] = "Analysis tables (all formulas, driven by the Dashboard filters)"
an["A1"].font = f(14, True, WINE)
an["A3"], an["B3"] = "Hotel filter", '=IF(Dashboard!$AJ$1="All Hotels","*",Dashboard!$AJ$1)'
an["A4"], an["B4"] = "Year filter", '=IF(Dashboard!$AW$1="All Years","<>",Dashboard!$AW$1)'
an["C3"] = "a star matches every hotel"
an["C4"] = "not blank matches every year"
for c in ["C3", "C4"]:
    an[c].font = f(9, False, MUTE, True)
wb.defined_names["fHotel"] = DefinedName("fHotel", attr_text="Analysis!$B$3")
wb.defined_names["fYear"] = DefinedName("fYear", attr_text="Analysis!$B$4")
FLT = f"{H},fHotel,{YR},fYear"


def hdr(ws, row, labels, start=1):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=start + i, value=t)
        c.font = f(11, True, PAPER)
        c.fill = fill(WINE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def section(ws, row, title):
    ws.cell(row=row, column=1, value=title).font = f(12, True, WINE)


PCT, EUR, EURM, NUM = "0.0%", "€#,##0", '€#,##0.0,,"m"', "#,##0"

# KPIs
section(an, 6, "Headline figures")
kpis = [
    ("Bookings", f"=COUNTIFS({FLT})", NUM),
    ("Cancelled bookings", f"=COUNTIFS({FLT},{CAN},1)", NUM),
    ("Cancellation rate", "=IFERROR(B8/B7,0)", PCT),
    ("Room revenue earned (EUR)", f"=SUMIFS({VAL},{FLT},{CAN},0)", EUR),
    ("Room revenue lost to cancellations (EUR)", f"=SUMIFS({VAL},{FLT},{CAN},1)", EUR),
    ("Share of booked value lost", "=IFERROR(B11/(B10+B11),0)", PCT),
    ("Average daily rate of stays (EUR)", f"=IFERROR(AVERAGEIFS({ADR},{FLT},{CAN},0),0)", "€#,##0.00"),
    ("Average nights per stay", f"=IFERROR(AVERAGEIFS({NIG},{FLT},{CAN},0),0)", "0.0"),
    ("Cancellation rate, non refundable deposits", f'=IFERROR(COUNTIFS({FLT},{DEP},"Non Refund",{CAN},1)/COUNTIFS({FLT},{DEP},"Non Refund"),0)', PCT),
    ("Cancellation rate, no deposit", f'=IFERROR(COUNTIFS({FLT},{DEP},"No Deposit",{CAN},1)/COUNTIFS({FLT},{DEP},"No Deposit"),0)', PCT),
]
for i, (lab, fo, nf) in enumerate(kpis, start=7):
    an[f"A{i}"], an[f"B{i}"] = lab, fo
    an[f"B{i}"].number_format = nf
K = {lab: f"Analysis!$B${i}" for i, (lab, _, _) in enumerate(kpis, start=7)}

# Lead time
R_LT = 19
section(an, R_LT, "Cancellations by how far ahead the booking was made")
hdr(an, R_LT + 1, ["Booked ahead", "Bookings", "Cancelled", "Cancellation rate"])
for j, (_, nm) in enumerate(BANDS):
    r = R_LT + 2 + j
    an[f"A{r}"] = f"=Lookups!B{3 + j}"
    an[f"B{r}"] = f"=COUNTIFS({FLT},{BAND},A{r})"
    an[f"C{r}"] = f"=COUNTIFS({FLT},{BAND},A{r},{CAN},1)"
    an[f"D{r}"] = f"=IFERROR(C{r}/B{r},0)"
    an[f"D{r}"].number_format = PCT
    for c in "BC":
        an[f"{c}{r}"].number_format = NUM
LT0, LT1 = R_LT + 2, R_LT + 7

# Month
R_M = 29
section(an, R_M, "Month of arrival")
hdr(an, R_M + 1, ["Month", "Bookings", "Revenue earned (EUR)", "Revenue lost (EUR)", "Cancellation rate",
                  "City Hotel daily rate (EUR)", "Resort Hotel daily rate (EUR)"])
for j, m in enumerate(MONTHS):
    r = R_M + 2 + j
    an[f"A{r}"] = m
    an[f"H{r}"] = m[:3]
    an[f"B{r}"] = f"=COUNTIFS({FLT},{MON},A{r})"
    an[f"C{r}"] = f"=SUMIFS({VAL},{FLT},{MON},A{r},{CAN},0)"
    an[f"D{r}"] = f"=SUMIFS({VAL},{FLT},{MON},A{r},{CAN},1)"
    an[f"E{r}"] = f"=IFERROR(COUNTIFS({FLT},{MON},A{r},{CAN},1)/B{r},0)"
    an[f"F{r}"] = f'=IFERROR(AVERAGEIFS({ADR},{H},"City Hotel",{YR},fYear,{MON},A{r},{CAN},0),0)'
    an[f"G{r}"] = f'=IFERROR(AVERAGEIFS({ADR},{H},"Resort Hotel",{YR},fYear,{MON},A{r},{CAN},0),0)'
    an[f"B{r}"].number_format = NUM
    for c in "CD":
        an[f"{c}{r}"].number_format = EUR
    an[f"E{r}"].number_format = PCT
    for c in "FG":
        an[f"{c}{r}"].number_format = "€#,##0.0"
M0, M1 = R_M + 2, R_M + 13

# Segment
R_S = 45
section(an, R_S, "Market segment")
hdr(an, R_S + 1, ["Segment", "Bookings", "Cancelled", "Cancellation rate", "Revenue lost (EUR m)", "Code"])
for j, s in enumerate(SEGMENTS):
    r = R_S + 2 + j
    an[f"F{r}"] = s
    an[f"A{r}"] = f"=INDEX(Lookups!$H$3:$H$9,MATCH(F{r},Lookups!$G$3:$G$9,0))"
    an[f"B{r}"] = f"=COUNTIFS({FLT},{SEG},F{r})"
    an[f"C{r}"] = f"=COUNTIFS({FLT},{SEG},F{r},{CAN},1)"
    an[f"D{r}"] = f"=IFERROR(C{r}/B{r},0)"
    an[f"E{r}"] = f"=SUMIFS({VAL},{FLT},{SEG},F{r},{CAN},1)"
    for c in "BC":
        an[f"{c}{r}"].number_format = NUM
    an[f"D{r}"].number_format = PCT
    an[f"E{r}"].number_format = '€#,##0.0,,"m"'
S0, S1 = R_S + 2, R_S + 2 + len(SEGMENTS) - 1

# Countries
R_C = 56
section(an, R_C, "Top ten guest countries")
hdr(an, R_C + 1, ["Country", "Bookings", "Cancelled", "Cancellation rate", "Code"])
for j, (cd, _) in enumerate(COUNTRIES[:10]):
    r = R_C + 2 + j
    an[f"E{r}"] = cd
    an[f"A{r}"] = f"=INDEX(Lookups!$E$3:$E$14,MATCH(E{r},Lookups!$D$3:$D$14,0))"
    an[f"B{r}"] = f"=COUNTIFS({FLT},{CTRY},E{r})"
    an[f"C{r}"] = f"=COUNTIFS({FLT},{CTRY},E{r},{CAN},1)"
    an[f"D{r}"] = f"=IFERROR(C{r}/B{r},0)"
    for c in "BC":
        an[f"{c}{r}"].number_format = NUM
    an[f"D{r}"].number_format = PCT
C0, C1 = R_C + 2, R_C + 11
an[f"A{C1 + 1}"] = "Rest of the world, cancellation rate"
an[f"D{C1 + 1}"] = f"=IFERROR((B8-SUM(C{C0}:C{C1}))/(B7-SUM(B{C0}:B{C1})),0)"
an[f"D{C1 + 1}"].number_format = PCT

# Guest behaviour
R_G = 71
section(an, R_G, "Guest behaviour")
hdr(an, R_G + 1, ["Guest group", "Bookings", "Cancelled", "Cancellation rate"])
groups = [
    ("First time guests", f"{REP},0", "First time"), ("Repeat guests", f"{REP},1", "Repeat"),
    ("No special requests", f"{REQ},0", "No request"), ("One special request", f"{REQ},1", "One request"),
    ("Two or more requests", f'{REQ},">=2"', "Two or more"),
]
for j, (lab, crit, short) in enumerate(groups):
    r = R_G + 2 + j
    an[f"A{r}"] = lab
    an[f"I{r}"] = short
    an[f"B{r}"] = f"=COUNTIFS({FLT},{crit})"
    an[f"C{r}"] = f"=COUNTIFS({FLT},{crit},{CAN},1)"
    an[f"D{r}"] = f"=IFERROR(C{r}/B{r},0)"
    for c in "BC":
        an[f"{c}{r}"].number_format = NUM
    an[f"D{r}"].number_format = PCT
G0, G1 = R_G + 2, R_G + 6
an.column_dimensions["A"].width = 44
for c in "BCDEFG":
    an.column_dimensions[c].width = 18

# ---------- What If ----------
wi["A1"] = "What if we prevent some cancellations?"
wi["A1"].font = f(16, True, WINE)
wi["A2"] = "Change the blue cell. The result follows the hotel and year chosen on the Dashboard."
wi["A2"].font = f(11, False, MUTE, True)
wi["A4"], wi["B4"] = "Share of cancellations prevented", 0.10
wi["B4"].font = f(12, True, "0000FF")
wi["B4"].fill = fill("FFF8D6")
wi["B4"].number_format = "0%"
wi["C4"] = "Input: for example a deposit rule, reminder messages or a better group policy"
wi["A6"], wi["B6"] = "Revenue lost to cancellations now (EUR)", f"={K['Room revenue lost to cancellations (EUR)']}"
wi["A7"], wi["B7"] = "Revenue won back (EUR)", "=B6*B4"
wi["A8"], wi["B8"] = "Room revenue earned now (EUR)", f"={K['Room revenue earned (EUR)']}"
wi["A9"], wi["B9"] = "Room revenue after the change (EUR)", "=B8+B7"
wi["A10"], wi["B10"] = "Growth in room revenue", "=IFERROR(B7/B8,0)"
wi["A11"], wi["B11"] = "Cancellation rate now", f"={K['Cancellation rate']}"
wi["A12"], wi["B12"] = "Cancellation rate after the change", "=B11*(1-B4)"
for r in [6, 7, 8, 9]:
    wi[f"B{r}"].number_format = EUR
for r in [10, 11, 12]:
    wi[f"B{r}"].number_format = PCT
wi["B9"].font = f(12, True, WINE)
wi["A14"] = "Scenario table"
wi["A14"].font = f(12, True, WINE)
hdr(wi, 15, ["Cancellations prevented", "Revenue won back (EUR)", "Growth in room revenue", "Cancellation rate after"])
for j, s in enumerate([0.05, 0.10, 0.15, 0.20, 0.25]):
    r = 16 + j
    wi[f"A{r}"] = s
    wi[f"A{r}"].font = f(11, False, "0000FF")
    wi[f"A{r}"].number_format = "0%"
    wi[f"B{r}"] = f"=$B$6*A{r}"
    wi[f"C{r}"] = f"=IFERROR(B{r}/$B$8,0)"
    wi[f"D{r}"] = f"=$B$11*(1-A{r})"
    wi[f"B{r}"].number_format = EUR
    wi[f"C{r}"].number_format = PCT
    wi[f"D{r}"].number_format = PCT
wi["A22"] = ("Assumption: every prevented cancellation becomes a stay at the price booked. "
             "In practice some rooms would have been resold, so read these figures as the upper limit.")
wi["A22"].font = f(10, False, MUTE, True)
wi.column_dimensions["A"].width = 40
for c in "BCD":
    wi.column_dimensions[c].width = 24

# ---------- Notes ----------
notes = [
    ("Hotel Booking Demand", None),
    ("Source", "Hotel Booking Demand Datasets, Antonio, Almeida and Nunes, Data in Brief 22 (2019), published on Kaggle. Two hotels in Portugal: a city hotel in Lisbon and a resort hotel in the Algarve, for guests due to arrive between 1 July 2015 and 31 August 2017."),
    ("Rows", f"{len(raw):,} bookings in the original file; {N:,} after cleaning."),
    ("Cleaning 1", f"Removed {int(((raw.adults + raw.children.fillna(0) + raw.babies) == 0).sum())} bookings with no adults, children or babies."),
    ("Cleaning 2", "Removed one booking with a negative daily rate and one with a daily rate of 5,400, far above every other booking."),
    ("Cleaning 3", "Filled missing children with 0 and missing country with Unknown. Meal code Undefined is treated as SC (no meal), as the source paper describes."),
    ("Cleaning 4", "Kept identical rows. The file has no booking reference, and identical rows are most likely separate bookings made together, such as groups."),
    ("Cancelled", "1 when the booking was cancelled or the guest did not show up (no show)."),
    ("Booking Value", "Average daily rate multiplied by the nights booked (weekend plus week nights). Revenue earned is the value of bookings that were not cancelled; revenue lost is the value of cancelled bookings."),
    ("Currency", "Daily rates are in euros as recorded by the two hotels."),
    ("Lead time", "Days between the booking date and the arrival date, grouped into bands with LOOKUP against the Lookups sheet."),
    ("Filters", "The Hotel and Arrival year boxes on the Dashboard feed the criteria cells on the Analysis sheet (named fHotel and fYear), which every COUNTIFS, SUMIFS and AVERAGEIFS uses."),
]
for i, (a, b) in enumerate(notes, start=1):
    nt[f"A{i}"] = a
    if b:
        nt[f"B{i}"] = b
        nt[f"B{i}"].alignment = Alignment(wrap_text=True, vertical="top")
        nt[f"A{i}"].font = f(11, True)
        nt[f"A{i}"].alignment = Alignment(vertical="top")
nt["A1"].font = f(16, True, WINE)
nt.column_dimensions["A"].width = 16
nt.column_dimensions["B"].width = 110

# ---------- Dashboard: one page, dark ----------
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, Font as DFont
from openpyxl.chart.legend import Legend

PAGE, CARD, EDGE, GRID = "14161B", "1C1F26", "2C3039", "343945"
TXT, TXT2 = "F3EFE8", "CFC8BD"
GOLD, PLUM, CORAL = "C4924C", "9B7FD1", "E06C7D"
GOLD_T = "2A251D"
NCOL = 56  # grid columns A..BD


def df(size=11, bold=False, color=TXT, italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


dash.sheet_view.showGridLines = False
dash.sheet_view.showRowColHeaders = False
dash.sheet_view.zoomScale = 62
for i in range(1, NCOL + 1):
    dash.column_dimensions[L(i)].width = 3.6
dash.column_dimensions["A"].width = 1.5
dash.column_dimensions["B"].width = 1.5
for r in range(1, 46):
    for cc in range(1, NCOL + 8):
        dash.cell(row=r, column=cc).fill = fill(PAGE)

edge = Side(style="thin", color=EDGE)


def paint(r0, r1, c0, c1, color, border=None):
    for r in range(r0, r1 + 1):
        for cc in range(c0, c1 + 1):
            cell = dash.cell(row=r, column=cc)
            cell.fill = fill(color)
            if border:
                cell.border = Border(left=border if cc == c0 else None, right=border if cc == c1 else None,
                                     top=border if r == r0 else None, bottom=border if r == r1 else None)


def put(r0, c0, r1, c1, value, font, align):
    if (r0, c0) != (r1, c1):
        dash.merge_cells(start_row=r0, start_column=c0, end_row=r1, end_column=c1)
    c = dash.cell(row=r0, column=c0, value=value)
    c.font = font
    c.alignment = align
    return c


heights = {1: 34, 2: 16, 3: 6, 4: 15, 5: 30, 6: 15, 7: 6, 8: 26, 9: 6, 10: 20}
for r, h in heights.items():
    dash.row_dimensions[r].height = h

# title row with filters on the right
put(1, 3, 1, 30, "Hotel Booking Demand", df(24, True, GOLD), Alignment(vertical="center"))
put(2, 3, 2, 40, "City hotel in Lisbon and resort hotel in the Algarve, guests arriving July 2015 to August 2017. "
    "Prepared by Charity Umoh, Business Analyst.", df(10, False, TXT2), Alignment(vertical="center"))
put(1, 33, 1, 35, "Hotel", df(10, True, TXT2), Alignment(horizontal="right", vertical="center"))
put(1, 46, 1, 48, "Year", df(10, True, TXT2), Alignment(horizontal="right", vertical="center"))
gold_edge = Side(style="medium", color=GOLD)
for c0, c1, val in ((36, 44, "All Hotels"), (49, 54, "All Years")):
    for cc in range(c0, c1 + 1):
        cell = dash.cell(row=1, column=cc)
        cell.fill = fill(GOLD_T)
        cell.border = Border(top=gold_edge, bottom=gold_edge, left=gold_edge if cc == c0 else None,
                             right=gold_edge if cc == c1 else None)
    put(1, c0, 1, c1, val, df(11, True, GOLD), Alignment(horizontal="center", vertical="center"))
put(2, 41, 2, 54, "Pick a hotel and year in the gold boxes", df(9, False, TXT2, True),
    Alignment(horizontal="right", vertical="center"))
HOTEL_CELL, YEAR_CELL = "AJ1", "AW1"
dv1 = DataValidation(type="list", formula1="=Lookups!$J$2:$J$4", allow_blank=False)
dv2 = DataValidation(type="list", formula1="=Lookups!$K$2:$K$5", allow_blank=False)
dash.add_data_validation(dv1)
dash.add_data_validation(dv2)
dv1.add(HOTEL_CELL)
dv2.add(YEAR_CELL)

# KPI cards: 5 x 8 columns, gaps of 3
cards = [
    ("BOOKINGS", f"={K['Bookings']}", NUM, f'=TEXT({K["Cancelled bookings"]},"#,##0")&" cancelled"', TXT),
    ("CANCELLATION RATE", f"={K['Cancellation rate']}", PCT, '="of all bookings"', PLUM),
    ("REVENUE EARNED", f"={K['Room revenue earned (EUR)']}", EURM, '="from stays that went ahead"', GOLD),
    ("REVENUE LOST", f"={K['Room revenue lost to cancellations (EUR)']}", EURM,
     f'="€"&TEXT({K["Share of booked value lost"]}*100,"0")&" of every €100 booked"', PLUM),
    ("AVERAGE DAILY RATE", f"={K['Average daily rate of stays (EUR)']}", "€#,##0",
     f'=TEXT({K["Average nights per stay"]},"0.0")&" nights per stay"', TXT),
]
for i, (lab, fo, nf, sub, vcol) in enumerate(cards):
    c0 = 3 + i * 11
    c1 = c0 + 7
    paint(4, 6, c0, c1, CARD)
    accent = Side(style="thick", color=GOLD if vcol == TXT else vcol)
    for cc in range(c0, c1 + 1):
        dash.cell(row=4, column=cc).border = Border(top=accent)
    put(4, c0, 4, c1, lab, df(8, True, TXT2), Alignment(indent=1, vertical="center"))
    v = put(5, c0, 5, c1, fo, df(20, True, vcol), Alignment(horizontal="left", indent=1, vertical="center"))
    v.number_format = nf
    put(6, c0, 6, c1, sub, df(9, True, TXT2), Alignment(indent=1, vertical="center"))

# story line
LT_LONG = f"(Analysis!C{LT0 + 4}+Analysis!C{LT0 + 5})/(Analysis!B{LT0 + 4}+Analysis!B{LT0 + 5})"
paint(8, 8, 3, 54, CARD)
dash.cell(row=8, column=3).border = Border(left=Side(style="thick", color=GOLD))
put(8, 3, 8, 54,
    f'="The story: cancellations cost "&TEXT({K["Room revenue lost to cancellations (EUR)"]},"€0.0,,")&"m, €"'
    f'&TEXT({K["Share of booked value lost"]}*100,"0")&" of every €100 booked. The risk sits in bookings made six months or more ahead ("'
    f'&TEXT(IFERROR({LT_LONG},0),"0%")&" cancel), group bookings ("&TEXT(Analysis!D{S0 + 2},"0%")&") and guests from Portugal ("'
    f'&TEXT(Analysis!D{C0},"0%")&")."',
    df(11, True, TXT), Alignment(vertical="center", indent=1))

# chart panels: 3 across, 2 down
P_COLS = [(3, 18), (21, 36), (39, 54)]
P_ROWS = [10, 25]
CH_ROWS = 10   # chart rows
for top in P_ROWS:
    dash.row_dimensions[top].height = 20
    for r in range(top + 1, top + 1 + CH_ROWS):
        dash.row_dimensions[r].height = 17
    for r in range(top + 1 + CH_ROWS, top + 1 + CH_ROWS + 3):
        dash.row_dimensions[r].height = 15
    dash.row_dimensions[top + 1 + CH_ROWS + 3].height = 8

panels = [
    "Revenue earned and lost by month",
    "Revenue lost by market segment",
    "Cancellation rate by booking lead time",
    "Average daily rate by month",
    "Cancellation rate, top ten countries",
    "Cancellation rate by guest behaviour",
]
MAXSEG = f"INDEX(Analysis!A{S0}:A{S1},MATCH(MAX(Analysis!E{S0}:E{S1}),Analysis!E{S0}:E{S1},0))"
MINPOS = lambda c: f"_xlfn.MINIFS(Analysis!{c}{M0}:{c}{M1},Analysis!{c}{M0}:{c}{M1},\">0\")"
ins = [
    (f'=TEXT({K["Room revenue lost to cancellations (EUR)"]},"€0.0,,")&"m was lost to cancellations. The biggest loss came in "'
     f'&INDEX(Analysis!A{M0}:A{M1},MATCH(MAX(Analysis!D{M0}:D{M1}),Analysis!D{M0}:D{M1},0))&", "&TEXT(MAX(Analysis!D{M0}:D{M1}),"€0.0,,")&"m."'),
    (f'={MAXSEG}&" lost the most, "&TEXT(MAX(Analysis!E{S0}:E{S1}),"€0.0,,")&"m. Groups cancel "&TEXT(Analysis!D{S0 + 2},"0%")'
     f'&"; direct bookings only "&TEXT(Analysis!D{S0 + 3},"0%")&"."'),
    (f'="Booked six to twelve months ahead, "&TEXT(Analysis!D{LT0 + 4},"0%")&" cancelled. Booked within a week, "&TEXT(Analysis!D{LT0},"0%")'
     f'&". The further ahead, the less firm the booking."'),
    (f'="The resort peaks at "&TEXT(MAX(Analysis!G{M0}:G{M1}),"€0")&" a night and falls to "&TEXT({MINPOS("G")},"€0")'
     f'&", so one lost peak room costs "&TEXT(IFERROR(MAX(Analysis!G{M0}:G{M1})/{MINPOS("G")},0),"0.0")&" quiet season rooms."'),
    (f'="Portugal, the home market, cancels "&TEXT(Analysis!D{C0},"0%")&" of its bookings. The United Kingdom, the next largest, cancels "'
     f'&TEXT(Analysis!D{C0 + 1},"0%")&"."'),
    (f'="Repeat guests cancel "&TEXT(Analysis!D{G0 + 1},"0%")&" against "&TEXT(Analysis!D{G0},"0%")&" for first timers. With no special request, "'
     f'&TEXT(Analysis!D{G0 + 2},"0%")&" cancel; with one, "&TEXT(Analysis!D{G0 + 3},"0%")&"."'),
]
anchors = []
k = 0
for top in P_ROWS:
    for c0, c1 in P_COLS:
        bottom = top + CH_ROWS + 3
        paint(top, bottom, c0, c1, CARD, edge)
        put(top, c0, top, c1, panels[k], df(11, True, TXT), Alignment(indent=1, vertical="center"))
        ir = top + CH_ROWS + 1
        paint(ir, bottom, c0, c1, GOLD_T)
        for r in range(ir, bottom + 1):
            dash.cell(row=r, column=c0).border = Border(left=Side(style="thick", color=GOLD))
        put(ir, c0, bottom, c1, ins[k], df(10, True, TXT), Alignment(wrap_text=True, vertical="center", indent=1))
        anchors.append(f"{L(c0)}{top + 1}")
        k += 1


def rich(color=TXT2, size=800, bold=False):
    cp = CharacterProperties(sz=size, b=bold, solidFill=color, latin=DFont(typeface=FONT))
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def style_chart(ch, legend=False):
    ch.width, ch.height = 11.2, 5.9
    ch.roundedCorners = False
    ch.graphical_properties = GraphicalProperties(solidFill=CARD, ln=LineProperties(noFill=True))
    ch.plot_area.graphicalProperties = GraphicalProperties(solidFill=CARD, ln=LineProperties(noFill=True))
    for ax in (ch.x_axis, ch.y_axis):
        ax.delete = False
        ax.txPr = rich()
        ax.spPr = GraphicalProperties(ln=LineProperties(solidFill=EDGE))
    if ch.y_axis.majorGridlines is not None:
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=GRID))
    if legend:
        ch.legend = Legend()
        ch.legend.position = "t"
        ch.legend.overlay = False
        ch.legend.txPr = rich(TXT, 800)
    else:
        ch.legend = None
    return ch


def labels(series, fmt):
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    series.dLbls.numFmt = fmt
    series.dLbls.txPr = rich(TXT, 800, True)
    for k_ in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(series.dLbls, k_, False)


def bar_series(s, base, highlight_idx, hi):
    s.graphicalProperties.solidFill = base
    s.graphicalProperties.line.noFill = True
    for idx in highlight_idx:
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = hi
        pt.graphicalProperties.line.noFill = True
        s.dPt.append(pt)


# 1 money by month
ch = BarChart()
ch.type, ch.grouping, ch.overlap, ch.gapWidth = "col", "stacked", 100, 40
ch.add_data(Reference(an, min_col=3, max_col=4, min_row=M0 - 1, max_row=M1), titles_from_data=True)
ch.set_categories(Reference(an, min_col=8, min_row=M0, max_row=M1))
for s_, col_ in zip(ch.series, [GOLD, PLUM]):
    s_.graphicalProperties.solidFill = col_
    s_.graphicalProperties.line.solidFill = CARD
ch.y_axis.numFmt = '€#,##0,,"m"'
dash.add_chart(style_chart(ch, legend=True), anchors[0])

# 2 lost money by segment
ch = BarChart()
ch.type, ch.gapWidth = "bar", 40
ch.add_data(Reference(an, min_col=5, min_row=S0 - 1, max_row=S1 - 2), titles_from_data=True)
ch.set_categories(Reference(an, min_col=1, min_row=S0, max_row=S1 - 2))
bar_series(ch.series[0], GOLD, [0, 2], PLUM)
labels(ch.series[0], '€#,##0.0,,"m"')
ch.y_axis.numFmt = '€#,##0,,"m"'
ch.y_axis.delete = True
ch.y_axis.majorGridlines = None
ch.x_axis.scaling.orientation = "maxMin"
dash.add_chart(style_chart(ch), anchors[1])
ch.y_axis.delete = True

# 3 lead time
ch = BarChart()
ch.type, ch.gapWidth = "col", 50
ch.add_data(Reference(an, min_col=4, min_row=LT0 - 1, max_row=LT1), titles_from_data=True)
ch.set_categories(Reference(an, min_col=1, min_row=LT0, max_row=LT1))
bar_series(ch.series[0], GOLD, [4, 5], PLUM)
labels(ch.series[0], "0%")
ch.y_axis.numFmt = "0%"
dash.add_chart(style_chart(ch), anchors[2])

# 4 ADR
ch = LineChart()
ch.add_data(Reference(an, min_col=6, max_col=7, min_row=M0 - 1, max_row=M1), titles_from_data=True)
ch.set_categories(Reference(an, min_col=8, min_row=M0, max_row=M1))
for s_, col_ in zip(ch.series, [GOLD, PLUM]):
    s_.graphicalProperties.line.solidFill = col_
    s_.graphicalProperties.line.width = 25400
    s_.smooth = False
ch.y_axis.numFmt = "€#,##0"
dash.add_chart(style_chart(ch, legend=True), anchors[3])

# 5 countries
ch = BarChart()
ch.type, ch.gapWidth = "bar", 35
ch.add_data(Reference(an, min_col=4, min_row=C0 - 1, max_row=C1), titles_from_data=True)
ch.set_categories(Reference(an, min_col=1, min_row=C0, max_row=C1))
bar_series(ch.series[0], GOLD, [0], PLUM)
labels(ch.series[0], "0%")
ch.y_axis.numFmt = "0%"
ch.x_axis.scaling.orientation = "maxMin"
dash.add_chart(style_chart(ch), anchors[4])
ch.y_axis.delete = True
ch.y_axis.majorGridlines = None

# 6 behaviour
ch = BarChart()
ch.type, ch.gapWidth = "col", 50
ch.add_data(Reference(an, min_col=4, min_row=G0 - 1, max_row=G1), titles_from_data=True)
ch.set_categories(Reference(an, min_col=9, min_row=G0, max_row=G1))
bar_series(ch.series[0], GOLD, [0, 2], PLUM)
labels(ch.series[0], "0%")
ch.y_axis.numFmt = "0%"
dash.add_chart(style_chart(ch), anchors[5])

# proposals and data check strip
RR = 40
dash.row_dimensions[RR].height = 30
dash.row_dimensions[RR + 1].height = 6
dash.row_dimensions[RR + 2].height = 14
paint(RR, RR, 3, 36, CARD)
dash.cell(row=RR, column=3).border = Border(left=Side(style="thick", color=GOLD))
put(RR, 3, RR, 36,
    f'="Proposals: deposits on bookings made six months ahead ("&TEXT(IFERROR({LT_LONG},0),"0%")&" cancel); a firmer group policy ("'
    f'&TEXT(Analysis!D{S0 + 2},"0%")&"); grow direct bookings ("&TEXT(Analysis!D{S0 + 3},"0%")&" cancel) and repeat guests ("&TEXT(Analysis!D{G0 + 1},"0%")'
    f'&"). Preventing one cancellation in ten wins back "&TEXT({K["Room revenue lost to cancellations (EUR)"]}*0.1,"€0.0,,")&"m."',
    df(9.5, True, TXT), Alignment(wrap_text=True, vertical="center", indent=1))
paint(RR, RR, 38, 54, "2A1C20")
dash.cell(row=RR, column=38).border = Border(left=Side(style="thick", color=CORAL))
put(RR, 38, RR, 54,
    f'="Data check: non refundable bookings cancelled "&TEXT({K["Cancellation rate, non refundable deposits"]},"0%")'
    f'&" of the time. Confirm how they are recorded before acting on deposits."',
    df(9.5, True, CORAL), Alignment(wrap_text=True, vertical="center", indent=1))
put(RR + 2, 3, RR + 2, 54, "Source: Hotel Booking Demand Datasets, Antonio, Almeida and Nunes, Data in Brief (2019). Daily rates in euros. "
    "Cancelled includes no shows. Working tables on the Analysis sheet; scenarios on the What If sheet.",
    df(8, False, TXT2, True), Alignment(vertical="center"))

dash.print_area = f"A1:{L(NCOL)}{RR + 2}"
dash.page_setup.orientation = "landscape"
dash.page_setup.paperSize = dash.PAPERSIZE_A4
dash.page_setup.fitToWidth = 1
dash.page_setup.fitToHeight = 1
dash.sheet_properties.pageSetUpPr.fitToPage = True
dash.print_options.horizontalCentered = True
dash.page_margins.left = dash.page_margins.right = 0.25
dash.page_margins.top = dash.page_margins.bottom = 0.3

for ws in (an, wi, lk):
    for row in ws.iter_rows():
        for c in row:
            if c.font.name != FONT:
                c.font = Font(name=FONT, size=c.font.size or 11, bold=c.font.bold, italic=c.font.italic,
                              color=c.font.color)
for ws in wb.worksheets:
    ws.sheet_properties.tabColor = "C4924C" if ws.title == "Dashboard" else "9B7FD1"

OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print("saved", OUT, N, "rows")
