"""Build the note-taking LCA workbook.

Run:  python build_model.py [output.xlsx]
Every result in the workbook is a live formula. Change a value on the Inputs
sheet and everything else follows.
"""
import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference, ScatterChart, Series
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula

OUT = sys.argv[1] if len(sys.argv) > 1 else "note_taking_LCA.xlsx"

APPLE = "https://www.apple.com/environment/pdf/products/ipad/iPad_Air_11-inch_and_13-inch_M4_PER_Mar2026.pdf"
DESNZ = "https://assets.publishing.service.gov.uk/media/6722566a3758e4604742aa1e/ghg-conversion-factors-2024-condensed_set__for_most_users__v1_1.xlsx"
EMBER = "https://ember-climate.org/insights/research/global-electricity-review-2023/"
EMBER_EU = "https://ember-energy.org/latest-insights/european-electricity-review-2023/eu-electricity-trends"
SPECS = "https://www.apple.com/ug/ipad-air/specs/"
PEN = "https://climatecost.org/wiki/writing-instruments/"

# ---------------------------------------------------------------- styles
NAVY = "0B2A5B"
F = lambda **k: Font(name="Arial", size=k.pop("size", 10), **k)
TITLE = F(size=16, bold=True, color=NAVY)
HEAD = F(bold=True, color="FFFFFF")
BOLD = F(bold=True)
NOTE = F(size=9, italic=True, color="595959")
BLUE = F(color="0000FF")
GREEN = F(color="008000")
BLACK = F()
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
ASSUME_FILL = PatternFill("solid", fgColor="FFF2A8")
WARN_FILL = PatternFill("solid", fgColor="FBE4D5")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

wb = Workbook()


def sheet(name, widths, title, subtitle=None, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = name
    ws.sheet_view.showGridLines = False
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws["A1"] = title
    ws["A1"].font = TITLE
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = NOTE
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def header(ws, row, labels, col=1):
    for i, text in enumerate(labels):
        c = ws.cell(row, col + i, text)
        c.font, c.fill, c.border = HEAD, HEAD_FILL, BOX
        c.alignment = Alignment(wrap_text=True, vertical="center")


def put(ws, ref, value, fmt=None, font=None):
    c = ws[ref]
    c.value = value
    c.border = BOX
    if font is None:
        is_formula = isinstance(value, str) and value.startswith("=")
        if is_formula:
            font = GREEN if "!" in value else BLACK
        elif isinstance(value, (int, float)):
            font = BLUE
        else:
            font = BLACK
    c.font = font
    if fmt:
        c.number_format = fmt
    return c


def name(label, sheet_name, ref):
    col, row = re.match(r"([A-Z]+)(\d+)", ref).groups()
    wb.defined_names[label] = DefinedName(label, attr_text=f"'{sheet_name}'!${col}${row}")


results = sheet("Results", {"A": 46, "B": 16, "C": 16, "D": 16, "E": 16, "F": 16},
                "Digital vs handwritten notes: results",
                "kg CO2e per student-year. Breakdown below is the process-based LCA with published emission factors.",
                first=True)
inputs = sheet("Inputs", {"A": 46, "B": 14, "C": 11, "D": 11, "E": 11, "F": 70},
               "Inputs",
               "Blue = value you can change. Yellow = our assumption or weak source: check these before presenting.")

# ---------------------------------------------------------------- inputs
# (name, label, unit, base, low, high, format, assumption?, source)
GROUPS = [
    ("Handwritten notes", [
        ("pages", "A4 sheets used per year", "sheets", 600, 300, 3000, "#,##0", False,
         "Group 17 survey (slides 5, 8). High case = heavy-use scenario."),
        ("paper_gsm", "Paper weight", "g/m2", 80, 70, 90, "0", False,
         "Standard office paper. A4 = 0.21 x 0.297 m, so 80 g/m2 is 5 g per sheet."),
        ("ef_paper", "Paper production factor", "kg CO2e/kg", 1.044, 1.044, 1.339, "0.000", False,
         "UK DESNZ 2024, Material use: paper. Base and low = recycled (1.044), high = virgin (1.339). " + DESNZ),
        ("share_landfill", "Share of used paper sent to landfill", "%", 0.20, 0.0, 1.0, "0%", True,
         "Assumption: most paper is recycled. Test 0% and 100%."),
        ("ef_landfill", "Landfill factor, paper", "kg CO2e/kg", 1.164, 1.164, 1.164, "0.000", False,
         "UK DESNZ 2024, Waste disposal: paper, landfill. " + DESNZ),
        ("ef_recycle", "Recycling factor, paper (transport only)", "kg CO2e/kg", 0.0064, 0.0064, 0.0064, "0.0000", False,
         "UK DESNZ 2024, Waste disposal: paper, closed-loop. " + DESNZ),
        ("pens", "Pens used per year", "pens", 10, 3, 50, "0", False,
         "Group 17 survey. High case = heavy-use scenario."),
        ("ef_pen", "Footprint per disposable pen", "kg CO2e", 0.030, 0.020, 0.055, "0.000", True,
         "Secondary web sources report about 20-55 g. Weak source: replace with a published LCA if you find one. " + PEN),
    ]),
    ("Tablet", [
        ("tab_total", "iPad Air 11-inch, whole-life footprint", "kg CO2e", 74, 63, 93, "0", False,
         "Apple Product Environmental Report, M4, Wi-Fi + Cellular 128 GB = 74. High = 512 GB (93). Low = -15% (our uncertainty). " + APPLE),
        ("share_prod", "of which: production", "%", 0.70, 0.70, 0.70, "0.0%", False,
         "Same report: materials 28% + manufacturing electricity 41% + renewables 1%. Apple shows the split for the 13-inch; applied to the 11-inch."),
        ("share_transport", "of which: transport", "%", 0.11, 0.11, 0.11, "0.0%", False, "Same report."),
        ("share_use", "of which: use (replaced by our own estimate below)", "%", 0.18, 0.18, 0.18, "0.0%", False,
         "Same report, over 4 years of general use. Used only as a cross-check."),
        ("share_eol", "of which: end of life", "%", 0.005, 0.005, 0.005, "0.0%", False,
         "Same report states '<1%'."),
        ("pencil_kg", "Stylus (Apple Pencil) footprint", "kg CO2e", 4, 2, 8, "0.0", True,
         "Assumption: no Apple report found for the Pencil."),
        ("lifetime", "Years the tablet is used", "years", 4, 2, 6, "0", False,
         "Group 17 survey (48% answered 4 years). Apple also assumes 4."),
        ("alloc", "Share of the tablet's footprint due to note-taking", "%", 1.0, 0.5, 1.0, "0%", True,
         "50% = tablet also used for other things."),
        ("charges", "Full battery charges per year", "charges", 150, 75, 365, "0", True,
         "Assumption: about 3 per week."),
        ("battery_wh", "Battery capacity", "Wh", 28.93, 28.93, 28.93, "0.00", True,
         "Apple tech specs page; confirm it refers to the 11-inch model. " + SPECS),
        ("charger_eff", "Charger efficiency", "%", 0.878, 0.878, 0.878, "0.0%", False,
         "Apple report, 20 W adapter at 230 V. " + APPLE),
        ("grid", "Electricity carbon intensity", "kg CO2/kWh", 0.436, 0.255, 0.600, "0.000", False,
         "Ember: world 2022 = 0.436, EU 2022 = 0.255. High = our coal-heavy case. " + EMBER + " ; " + EMBER_EU),
    ]),
    ("Survey", [
        ("users_paper", "Students taking notes on paper", "students", 53, 53, 53, "0", False, "Group 17 survey, 80 answers (slide 15)."),
        ("users_tablet", "Students taking notes on a tablet", "students", 27, 27, 27, "0", False, "Group 17 survey."),
    ]),
]

P = {}  # name -> dict with row and values
row = 4
for group, items in GROUPS:
    inputs.cell(row, 1, group).font = F(size=12, bold=True, color=NAVY)
    row += 1
    header(inputs, row, ["Parameter", "Unit", "Base", "Low", "High", "Source / reason"])
    row += 1
    for key, label, unit, base, low, high, fmt, assumed, source in items:
        put(inputs, f"A{row}", label)
        put(inputs, f"B{row}", unit)
        for col, val in zip("CDE", (base, low, high)):
            c = put(inputs, f"{col}{row}", val, fmt)
            if assumed:
                c.fill = ASSUME_FILL
        put(inputs, f"F{row}", source, font=NOTE)
        inputs[f"F{row}"].alignment = WRAP
        inputs.row_dimensions[row].height = max(15, 13 * (len(source) // 78 + 1))
        name(key, "Inputs", f"C{row}")
        P[key] = dict(row=row, base=base, low=low, high=high, label=label, fmt=fmt)
        row += 1
    row += 1

# ---------------------------------------------------------------- process LCA
proc = sheet("Process LCA", {"A": 46, "B": 16, "C": 16, "D": 66},
             "Process-based LCA", "Each line = quantity x emission factor. Formulas use the names from the Inputs sheet.")


def calc(ws, r, label, formula, unit, key=None, fmt="0.000", how=""):
    put(ws, f"A{r}", label)
    put(ws, f"B{r}", formula, fmt)
    put(ws, f"C{r}", unit)
    if how:
        put(ws, f"D{r}", how, font=NOTE)
    if key:
        name(key, ws.title, f"B{r}")


header(proc, 4, ["Handwritten notes", "Value", "Unit", "How"])
calc(proc, 5, "Paper mass per year", "=pages*0.21*0.297*paper_gsm/1000", "kg", "paper_kg", how="sheets x area x weight")
calc(proc, 6, "Paper production", "=paper_kg*ef_paper", "kg CO2e", "p_paper", how="mass x production factor")
calc(proc, 7, "Pens", "=pens*ef_pen", "kg CO2e", "p_pens", how="pens x footprint per pen")
calc(proc, 8, "Paper disposal", "=paper_kg*(share_landfill*ef_landfill+(1-share_landfill)*ef_recycle)", "kg CO2e", "p_eol", how="landfill and recycling mix")
calc(proc, 9, "TOTAL handwritten", "=p_paper+p_pens+p_eol", "kg CO2e", "total_paper")
proc["A9"].font = proc["B9"].font = BOLD

header(proc, 11, ["Tablet", "Value", "Unit", "How"])
calc(proc, 12, "Production, whole device + stylus", "=tab_total*share_prod+pencil_kg", "kg CO2e", "dev_prod", how="paid once")
calc(proc, 13, "Transport, whole device", "=tab_total*share_transport", "kg CO2e", "dev_trans", how="paid once")
calc(proc, 14, "End of life, whole device", "=tab_total*share_eol", "kg CO2e", "dev_eol", how="paid once")
calc(proc, 15, "Production per year", "=alloc*dev_prod/lifetime", "kg CO2e", "t_prod", how="spread over lifetime")
calc(proc, 16, "Transport per year", "=alloc*dev_trans/lifetime", "kg CO2e", "t_trans", how="spread over lifetime")
calc(proc, 17, "Charging electricity per year", "=charges*battery_wh/charger_eff/1000", "kWh", "kwh_year", how="NOT divided by lifetime")
calc(proc, 18, "Use per year", "=alloc*kwh_year*grid", "kg CO2e", "t_use", how="energy x grid factor")
calc(proc, 19, "End of life per year", "=alloc*dev_eol/lifetime", "kg CO2e", "t_eol", how="spread over lifetime")
calc(proc, 20, "TOTAL tablet", "=t_prod+t_trans+t_use+t_eol", "kg CO2e", "total_tablet")
proc["A20"].font = proc["B20"].font = BOLD
calc(proc, 22, "Cross-check: Apple's own use-phase figure per year", "=tab_total*share_use/4", "kg CO2e",
     how="Apple's general-use estimate; ours should be the same order of size")

# ---------------------------------------------------------------- IO + hybrid
EXIO = json.load(open(Path(__file__).resolve().parent / "exiobase_results.json", encoding="utf-8"))
SECT = EXIO["sectors"]
NS = len(SECT)
LABELS = SECT + ["Tablet-year", "Paper-year"]
NT = len(LABELS)
C = [get_column_letter(2 + j) for j in range(NT)]  # data columns B, C, ...
widths = {"A": 46, **{c: 15 for c in C}}
io = sheet("IO and Hybrid", widths, "Input-output and tiered hybrid (EXIOBASE 2022)",
           "Source: " + EXIO["source"] + ". " + EXIO["gwp"] + ". Correction: " + EXIO["correction"] + ".")


def section(r, text):
    io[f"A{r}"] = text
    io[f"A{r}"].font = F(size=11, bold=True, color=NAVY)


section(4, "1. World transactions Z (million EUR): row sells to column")
header(io, 5, ["Sector"] + SECT)
for i, s_ in enumerate(SECT):
    put(io, f"A{6+i}", s_)
    for j in range(NS):
        put(io, f"{C[j]}{6+i}", round(EXIO["Z_meur"][i][j], 1), "#,##0")
rx, re_ = 6 + NS, 7 + NS
put(io, f"A{rx}", "Total output X (million EUR)")
put(io, f"A{re_}", "Direct emissions (kt CO2e)")
for j in range(NS):
    put(io, f"{C[j]}{rx}", round(EXIO["x_meur"][j], 1), "#,##0")
    put(io, f"{C[j]}{re_}", round(EXIO["emissions_kt"][j], 1), "#,##0")

base = re_ + 2
section(base, "2. What the student pays, split up (yellow = our assumption)")
header(io, base + 1, ["Item", "Value", "Unit"])
PRICES = [("price_tablet", "Tablet + stylus, shop price", 800, "EUR", "#,##0"),
          ("price_paper", "Paper per year, shop price", 8, "EUR", "#,##0"),
          ("price_pens", "Pens per year, shop price", 5, "EUR", "#,##0"),
          ("vat", "VAT in Italy (no emissions)", 0.22, "share", "0%"),
          ("retail_margin", "Retailer's margin", 0.25, "share", "0%"),
          ("overhead", "Maker's R&D and overheads, tablet only", 0.13, "share", "0%")]
r_ = base + 2
for key, label, val, unit, fmt in PRICES:
    put(io, f"A{r_}", label)
    put(io, f"B{r_}", val, fmt).fill = ASSUME_FILL
    put(io, f"C{r_}", unit)
    name(key, io.title, f"B{r_}")
    r_ += 1
DERIVED = [("tab_factory", "Tablet: price at factory gate", "=price_tablet/(1+vat)*(1-retail_margin)"),
           ("tab_retail", "Tablet: retailer's share", "=price_tablet/(1+vat)*retail_margin"),
           ("paper_factory", "Paper: price at factory gate", "=price_paper/(1+vat)*(1-retail_margin)"),
           ("pens_factory", "Pens: price at factory gate", "=price_pens/(1+vat)*(1-retail_margin)"),
           ("kit_retail", "Paper and pens: retailer's share", "=(price_paper+price_pens)/(1+vat)*retail_margin")]
for key, label, formula in DERIVED:
    put(io, f"A{r_}", label)
    put(io, f"B{r_}", formula, "#,##0.00")
    put(io, f"C{r_}", "EUR")
    name(key, io.title, f"B{r_}")
    r_ += 1

a0 = r_ + 1
section(a0, "3. Hybrid matrix A: the two right-hand columns link the economy to our two processes")
header(io, a0 + 1, ["A (inputs per unit)"] + LABELS)
first_a = a0 + 2
retail_i = SECT.index("Retail trade")
business_i = SECT.index("Business, IT and R&D services")
for i, lab in enumerate(LABELS):
    rr = first_a + i
    put(io, f"A{rr}", lab)
    for j in range(NT):
        ref = f"{C[j]}{rr}"
        if i < NS and j < NS:
            put(io, ref, f"={C[j]}{6+i}/{C[j]}${rx}", "0.000")
        elif j == NS and i == retail_i:
            put(io, ref, "=alloc*tab_retail/lifetime", "0.00")
        elif j == NS and i == business_i:
            put(io, ref, "=alloc*tab_factory*overhead/lifetime", "0.00")
        elif j == NS + 1 and i == retail_i:
            put(io, ref, "=kit_retail", "0.00")
        else:
            put(io, ref, 0, "0", font=BLACK)
rr_r = first_a + NT
put(io, f"A{rr_r}", "Direct emissions per unit r (kg per EUR, or per year)")
for j in range(NS):
    put(io, f"{C[j]}{rr_r}", f"={C[j]}{re_}/{C[j]}{rx}", "0.000")
put(io, f"{C[NS]}{rr_r}", "=total_tablet", "0.00")
put(io, f"{C[NS+1]}{rr_r}", "=total_paper", "0.00")

i0 = rr_r + 2
section(i0, "4. I - A")
for i in range(NT):
    put(io, f"A{i0+1+i}", LABELS[i])
    for j in range(NT):
        put(io, f"{C[j]}{i0+1+i}", f"={1 if i == j else 0}-{C[j]}{first_a+i}", "0.000")
l0 = i0 + NT + 2
section(l0, "5. Leontief inverse L = (I - A)^-1")
for i in range(NT):
    put(io, f"A{l0+1+i}", LABELS[i])
    for j in range(NT):
        put(io, f"{C[j]}{l0+1+i}", None, "0.000", font=BLACK)
l_range = f"B{l0+1}:{C[-1]}{l0+NT}"
io[f"B{l0+1}"] = ArrayFormula(l_range, f"=MINVERSE(B{i0+1}:{C[-1]}{i0+NT})")
m0 = l0 + NT + 2
section(m0, "6. Whole supply chain emissions per unit: m = r x L")
header(io, m0 + 1, [""] + LABELS)
put(io, f"A{m0+2}", "kg CO2e per EUR, or per year")
for j in range(NT):
    put(io, f"{C[j]}{m0+2}", None, "0.000", font=BLACK)
io[f"B{m0+2}"] = ArrayFormula(f"B{m0+2}:{C[-1]}{m0+2}", f"=MMULT(B{rr_r}:{C[-1]}{rr_r},{l_range})")

# regional multipliers from the full 49-region model
g0 = m0 + 4
section(g0, "7. Input-output results from the full 49-region model (kg CO2e per EUR, calculated in Python)")
header(io, g0 + 1, ["Where the product is made", "Computers", "Paper", "Pens", "Retail",
                    "Tablet, kg/year", "Paper, kg/year", "Ratio"])
AREAS = ["World", "China", "EU-27", "Italy"]
det = EXIO["multipliers_by_area"]
for i, area in enumerate(AREAS):
    rr = g0 + 2 + i
    put(io, f"A{rr}", area + (" (base case)" if area == "World" else ""))
    for col, key in zip("BCDE", ["computers", "paper", "other_goods", "retail"]):
        put(io, f"{col}{rr}", round(det[key][area], 4), "0.000")
    put(io, f"F{rr}", f"=alloc*(tab_factory*B{rr}+tab_retail*E{rr})/lifetime+t_use+t_eol", "0.0")
    put(io, f"G{rr}", f"=paper_factory*C{rr}+pens_factory*D{rr}+kit_retail*E{rr}+p_eol", "0.0")
    put(io, f"H{rr}", f"=F{rr}/G{rr}", '0.0"x"')
name("io_tablet", io.title, f"F{g0+2}")
name("io_paper", io.title, f"G{g0+2}")

s0 = g0 + 7
section(s0, "8. The methods side by side (kg CO2e per student-year)")
header(io, s0 + 1, ["Method", "Tablet", "Paper + pen", "Ratio"])
ic, ip, ig, ir = (C[SECT.index(k)] for k in ["Computers", "Paper products", "Other goods (pens)", "Retail trade"])
mr = m0 + 2
METHODS = [
    ("Process-based", "=total_tablet", "=total_paper"),
    ("Input-output (49 regions)", "=io_tablet", "=io_paper"),
    ("Tiered hybrid (process + missing services)", f"={C[NS]}{mr}", f"={C[NS+1]}{mr}"),
    ("Check: input-output with the 10-sector table above",
     f"=alloc*(tab_factory*{ic}{mr}+tab_retail*{ir}{mr})/lifetime+t_use+t_eol",
     f"=paper_factory*{ip}{mr}+pens_factory*{ig}{mr}+kit_retail*{ir}{mr}+p_eol"),
]
for i, (label, a, b) in enumerate(METHODS):
    rr = s0 + 2 + i
    put(io, f"A{rr}", label)
    put(io, f"B{rr}", a, "0.0")
    put(io, f"C{rr}", b, "0.0")
    put(io, f"D{rr}", f"=B{rr}/C{rr}", '0.0"x"')
name("hy_tablet", io.title, f"B{s0+4}")
name("hy_paper", io.title, f"C{s0+4}")
notes = ["Input-output follows money, so an expensive tablet gets a large footprint. Treat it as an upper estimate.",
         "Input-output uses the process figures for charging and disposal, which a purchase-based table does not capture.",
         "The 10-sector check is lower because merging all countries hides that factories use their own country's energy."]
for i, text in enumerate(notes):
    io[f"A{s0+7+i}"] = text
    io[f"A{s0+7+i}"].font = NOTE

# ---------------------------------------------------------------- results
r = results
r["A4"] = '="A tablet emits "&TEXT(total_tablet/total_paper,"0.0")&" times more CO2 than paper and pen per student-year"'
r["A4"].font = F(size=13, bold=True, color="C00000")
header(r, 6, ["Life cycle stage (kg CO2e)", "Paper + pen", "Tablet"])
for i, (label, a, b) in enumerate([("Production", "=p_paper+p_pens", "=t_prod"),
                                   ("Transport", 0, "=t_trans"),
                                   ("Use", 0, "=t_use"),
                                   ("End of life", "=p_eol", "=t_eol")]):
    put(r, f"A{7+i}", label)
    put(r, f"B{7+i}", a, "0.00", font=None if a else BLACK)
    put(r, f"C{7+i}", b, "0.00")
put(r, "A11", "TOTAL", font=BOLD)
put(r, "B11", "=SUM(B7:B10)", "0.00", font=BOLD)
put(r, "C11", "=SUM(C7:C10)", "0.00", font=BOLD)
r["A12"] = "Paper transport is already inside the production factor."
r["A12"].font = NOTE

header(r, 14, ["What it would take to break even", "Value", "Unit"])
calc(r, 15, "Sheets of paper per year to equal the tablet",
     "=(total_tablet-p_pens)/(paper_kg/pages*(ef_paper+share_landfill*ef_landfill+(1-share_landfill)*ef_recycle))",
     "sheets", "breakeven_pages", "#,##0")
calc(r, 16, "Years the tablet must last to equal paper",
     '=IF(total_paper>t_use,alloc*(dev_prod+dev_trans+dev_eol)/(total_paper-t_use),"never")',
     "years", "breakeven_years", "0.0")

header(r, 18, ["Survey-weighted (average student)", "kg CO2e", "Share"])
put(r, "A19", "Contribution of paper users")
put(r, "B19", "=users_paper/(users_paper+users_tablet)*total_paper", "0.00")
put(r, "C19", "=B19/(B19+B20)", "0%")
put(r, "A20", "Contribution of tablet users")
put(r, "B20", "=users_tablet/(users_paper+users_tablet)*total_tablet", "0.00")
put(r, "C20", "=B20/(B19+B20)", "0%")
r["A21"] = "This is a share of the group's total. It is not how much more one tablet user emits (that is the ratio in the headline)."
r["A21"].font = NOTE


header(r, 28, ["All three methods (kg CO2e per year)", "Paper + pen", "Tablet", "Tablet / paper"])
for i, (label, a, b) in enumerate([("Process-based", "=total_paper", "=total_tablet"),
                                   ("Input-output", "=io_paper", "=io_tablet"),
                                   ("Tiered hybrid", "=hy_paper", "=hy_tablet")]):
    rr = 29 + i
    put(r, f"A{rr}", label)
    put(r, f"B{rr}", a, "0.0")
    put(r, f"C{rr}", b, "0.0")
    put(r, f"D{rr}", f"=C{rr}/B{rr}", '0.0"x"')
r["A5"] = '="All three methods agree: between "&TEXT(MIN(D29:D31),"0.0")&" and "&TEXT(MAX(D29:D31),"0.0")&" times."'
r["A5"].font = F(size=10, bold=True, color=NAVY)


def style_chart(ch):
    ch.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill="D9D9D9")))
    if ch.x_axis.majorGridlines is not None:
        ch.x_axis.majorGridlines = None
    ch.roundedCorners = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    if ch.legend:
        ch.legend.position = "b"
        ch.legend.overlay = False


def titled(ch, title, x=None, y=None):
    ch.title = title
    ch.title.overlay = False
    if x:
        ch.x_axis.title = x
        ch.x_axis.title.overlay = False
    if y:
        ch.y_axis.title = y
        ch.y_axis.title.overlay = False


def colour(series, hex_):
    series.invertIfNegative = False
    series.graphicalProperties.solidFill = hex_
    series.graphicalProperties.line.solidFill = hex_


# stacked column: one column per system, from zero
helper_row = 23
r[f"A{helper_row}"] = "Chart data"
r[f"A{helper_row}"].font = NOTE
header(r, helper_row + 1, ["System", "Production", "Transport", "Use", "End of life"])
for i, (label, col) in enumerate([("Paper + pen", "B"), ("Tablet", "C")]):
    rr = helper_row + 2 + i
    put(r, f"A{rr}", label)
    for j, c in enumerate("BCDE"):
        put(r, f"{c}{rr}", f"={col}{7+j}", "0.00")
ch = BarChart()
ch.type, ch.grouping, ch.overlap, ch.gapWidth = "col", "stacked", 100, 60
ch.add_data(Reference(r, min_col=2, max_col=5, min_row=helper_row + 1, max_row=helper_row + 3), titles_from_data=True)
ch.set_categories(Reference(r, min_col=1, min_row=helper_row + 2, max_row=helper_row + 3))
for s, c in zip(ch.series, ["1F4E79", "5B9BD5", "ED7D31", "A5A5A5"]):
    colour(s, c)
titled(ch, "CO2 per student-year", y="kg CO2e")
style_chart(ch)
ch.y_axis.scaling.min = 0
ch.width, ch.height = 16, 8
r.add_chart(ch, "E6")

# ---------------------------------------------------------------- sensitivity
sens = sheet("Sensitivity", {"A": 46, "B": 11, "C": 11, "D": 17, "E": 17, "F": 12},
             "Sensitivity: which assumption matters most?",
             "Each row changes ONE input to its low or high value. Gap = tablet minus paper (kg CO2e per year). Above zero means the tablet is worse.")

GAP = ("alloc*((tab_total*(share_prod+share_transport+share_eol)+pencil_kg)/lifetime"
       "+charges*battery_wh/charger_eff/1000*grid)"
       "-(pages*0.21*0.297*paper_gsm/1000*(ef_paper+share_landfill*ef_landfill+(1-share_landfill)*ef_recycle)"
       "+pens*ef_pen)")
VARY = ["lifetime", "pages", "alloc", "tab_total", "share_landfill", "charges", "grid",
        "pencil_kg", "ef_paper", "pens", "ef_pen", "paper_gsm"]


def gap_value(**override):
    env = {k: v["base"] for k, v in P.items()}
    env.update(override)
    return eval(GAP, {}, env)


VARY.sort(key=lambda k: abs(gap_value(**{k: P[k]["high"]}) - gap_value(**{k: P[k]["low"]})), reverse=True)


def swap(key, col):
    return re.sub(rf"\b{key}\b", f"Inputs!${col}${P[key]['row']}", GAP)


header(sens, 4, ["Input changed", "Low value", "High value", "Change in gap at low", "Change in gap at high", "Gap flips?"])
put(sens, "A18", "Base gap, tablet minus paper")
put(sens, "B18", "=total_tablet-total_paper", "0.00")
name("base_gap", "Sensitivity", "B18")
for i, key in enumerate(VARY):
    rr = 5 + i
    put(sens, f"A{rr}", P[key]["label"])
    put(sens, f"B{rr}", f"=Inputs!D{P[key]['row']}", P[key]["fmt"])
    put(sens, f"C{rr}", f"=Inputs!E{P[key]['row']}", P[key]["fmt"])
    put(sens, f"D{rr}", f"={swap(key, 'D')}-base_gap", "+0.00;-0.00;0.00")
    put(sens, f"E{rr}", f"={swap(key, 'E')}-base_gap", "+0.00;-0.00;0.00")
    put(sens, f"F{rr}", f'=IF(OR(base_gap+D{rr}<0,base_gap+E{rr}<0),"YES","no")')

tor = BarChart()
tor.type, tor.grouping, tor.overlap, tor.gapWidth = "bar", "clustered", 100, 40
tor.add_data(Reference(sens, min_col=4, max_col=5, min_row=4, max_row=4 + len(VARY)), titles_from_data=True)
tor.set_categories(Reference(sens, min_col=1, min_row=5, max_row=4 + len(VARY)))
colour(tor.series[0], "5B9BD5")
colour(tor.series[1], "1F4E79")
titled(tor, "Change in the tablet-paper gap (kg CO2e)")
style_chart(tor)
tor.x_axis.scaling.orientation = "maxMin"
tor.x_axis.tickLblPos = "low"
tor.width, tor.height = 24, 11
sens.add_chart(tor, "A20")

# lifetime table
sens["A44"] = "Tablet lifetime (only the one-off emissions are spread over the years)"
sens["A44"].font = BOLD
header(sens, 45, ["Years used", "Tablet", "Paper + pen"])
for i in range(8):
    rr = 46 + i
    put(sens, f"A{rr}", i + 1, "0", font=BLACK)
    put(sens, f"B{rr}", f"=alloc*(dev_prod+dev_trans+dev_eol)/A{rr}+t_use", "0.00")
    put(sens, f"C{rr}", "=total_paper", "0.00")
lc = BarChart()
lc.add_data(Reference(sens, min_col=2, max_col=3, min_row=45, max_row=53), titles_from_data=True)
lc.set_categories(Reference(sens, min_col=1, min_row=46, max_row=53))
colour(lc.series[0], "1F4E79")
colour(lc.series[1], "70AD47")
titled(lc, "Keeping the tablet longer", x="Years used", y="kg CO2e per year")
style_chart(lc)
lc.width, lc.height = 18, 9
sens.add_chart(lc, "A55")

# break-even by pages
sens["A75"] = "Break-even by paper use"
sens["A75"].font = BOLD
header(sens, 76, ["Sheets per year", "Paper + pen", "Tablet"])
for i in range(11):
    rr = 77 + i
    put(sens, f"A{rr}", i * 400, "#,##0", font=BLACK)
    put(sens, f"B{rr}", f"=A{rr}*(paper_kg/pages)*(ef_paper+share_landfill*ef_landfill+(1-share_landfill)*ef_recycle)+p_pens", "0.00")
    put(sens, f"C{rr}", "=total_tablet", "0.00")
sc = ScatterChart()
xs = Reference(sens, min_col=1, min_row=77, max_row=87)
for col, c in ((2, "70AD47"), (3, "1F4E79")):
    s = Series(Reference(sens, min_col=col, min_row=76, max_row=87), xs, title_from_data=True)
    s.graphicalProperties.line.solidFill = c
    s.graphicalProperties.line.width = 28000
    s.smooth = False
    sc.series.append(s)
titled(sc, "Where the lines cross, both options are equal", x="A4 sheets per year", y="kg CO2e per year")
style_chart(sc)
sc.x_axis.scaling.min, sc.x_axis.scaling.max = 0, 4000
sc.width, sc.height = 18, 9
sens.add_chart(sc, "A89")

wb.save(OUT)
print("saved", OUT)
