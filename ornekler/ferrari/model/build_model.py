"""Builds Ferrari_RACE_valuation.xlsx from inputs.json. Run: python3 build_model.py"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "Ferrari_RACE_model.xlsx")
CFG = json.load(open(os.path.join(HERE, "inputs.json")))

F = "Arial"
BLUE = Font(name=F, color="0000FF", size=10)
BLACK = Font(name=F, color="000000", size=10)
GREEN = Font(name=F, color="008000", size=10)
BOLD = Font(name=F, bold=True, size=10)
HDR = Font(name=F, bold=True, size=10, color="FFFFFF")
TITLE = Font(name=F, bold=True, size=14)
ITAL = Font(name=F, italic=True, size=9, color="555555")
HFILL = PatternFill("solid", fgColor="8B0000")
SUB = PatternFill("solid", fgColor="EDEDED")
YEL = PatternFill("solid", fgColor="FFFF00")
THIN = Border(top=Side(style="thin"))
NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
EUR2 = '€#,##0.00;(€#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
MULT = '0.0"x"'
DATE = 'dd.mm.yyyy'

wb = Workbook()


def put(ws, ref, v, font=BLACK, fmt=None, fill=None, bold=False):
    c = ws[ref]
    c.value = v
    c.font = Font(name=F, size=10, bold=bold, color=font.color) if bold else font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def header(ws, row, labels, start=1):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=start + i, value=t)
        c.font = HDR
        c.fill = HFILL
        c.alignment = Alignment(horizontal="center" if i else "left", wrap_text=True)


def widths(ws, w):
    for k, v in w.items():
        ws.column_dimensions[k].width = v


# ---------------------------------------------------------------- README
ws = wb.active
ws.title = "README"
put(ws, "A1", "Ferrari N.V. (RACE) – investment decision model", font=TITLE)
put(ws, "A2", "Example analysis – valuation date 20 November 2026. Educational use only, not investment advice.", font=ITAL)
rows = [
    ("Legal name", "Ferrari N.V. (incorporated in the Netherlands, HQ Maranello, Italy)"),
    ("Listing / ticker", "Euronext Milan: RACE (price used); also NYSE: RACE"),
    ("Reporting currency", "EUR (IFRS); all figures in EUR million unless stated"),
    ("Valuation date", "20 November 2026"),
    ("Market price used", "€363.10 – Euronext Milan close, 20 Nov 2026 (see Market_Data)"),
    ("Investment horizon", "5–10 years; explicit forecast 2027–2035 + terminal value"),
]
for i, (a, b) in enumerate(rows):
    put(ws, f"A{4+i}", a, bold=True)
    put(ws, f"B{4+i}", b)
put(ws, "A11", "Colour legend", bold=True)
legend = [("Blue text", "hard-coded input: reported data or an assumption (source in column / comment)", BLUE),
          ("Black text", "formula", BLACK),
          ("Green text", "link to another sheet", GREEN),
          ("Yellow fill", "key assumption / scenario lever", BLACK)]
for i, (a, b, f) in enumerate(legend):
    c = put(ws, f"A{12+i}", a, font=f)
    if a == "Yellow fill":
        c.fill = YEL
    put(ws, f"B{12+i}", b)
put(ws, "A17", "Sheets", bold=True)
sheets = [("Historical", "Reported P&L, cash flow and net debt 2022–2025 and 9M 2025/9M 2026, with ratios"),
          ("Market_Data", "Price, share count, net cash bridge, market multiples"),
          ("Beta", "5-year monthly regression of RACE on STOXX Europe 600 and FTSE MIB"),
          ("WACC", "Cost of equity (CAPM), cost of debt, weights"),
          ("Assumptions", "Forecast drivers by scenario (Bear / Base / Bull)"),
          ("DCF", "Industrial FCFF DCF per scenario, equity bridge, value per share, reverse DCF"),
          ("Sensitivity", "Base-case value per share vs WACC and terminal growth"),
          ("Peers", "Trading-multiple cross-check"),
          ("AI_Audit", "Calculations behind the three corrections of the initial AI report")]
for i, (a, b) in enumerate(sheets):
    put(ws, f"A{18+i}", a, bold=True)
    put(ws, f"B{18+i}", b)
put(ws, "A28", "Main sources", bold=True)
for i, s in enumerate(CFG["sources"]):
    put(ws, f"A{29+i}", f"[{i+1}]")
    put(ws, f"B{29+i}", s)
widths(ws, {"A": 22, "B": 120})

# ---------------------------------------------------------------- Historical
hs = wb.create_sheet("Historical")
put(hs, "A1", "Historical financials (EUR m) – as reported", font=TITLE)
put(hs, "A2", "Blue = reported figures from Ferrari results releases [1][2][3]; black = calculated. 9M = nine months to 30 Sept.", font=ITAL)
cols = ["2022", "2023", "2024", "2025", "9M 2025", "9M 2026"]
header(hs, 4, ["EUR m"] + cols + ["Source"])
H = CFG["historical"]
hrow = {}
r = 5
for item in H:
    label, key = item["label"], item.get("key")
    if item.get("section"):
        c = put(hs, f"A{r}", label, bold=True)
        for j in range(1, 9):
            hs.cell(row=r, column=j).fill = SUB
        r += 1
        continue
    put(hs, f"A{r}", label, bold=item.get("bold", False))
    for j, v in enumerate(item["values"]):
        ref = f"{L(2+j)}{r}"
        if isinstance(v, str) and v.startswith("="):
            put(hs, ref, v, BLACK, item.get("fmt", NUM), bold=item.get("bold", False))
        elif v is not None:
            put(hs, ref, v, BLUE, item.get("fmt", NUM))
    if item.get("src"):
        put(hs, f"H{r}", item["src"], font=ITAL)
    if key:
        hrow[key] = r
    r += 1


def hfix(s):
    """replace {key} with row numbers, {c} with column letter placeholder kept"""
    for k, v in hrow.items():
        s = s.replace("{" + k + "}", str(v))
    return s

# second pass: formulas with {key}{c}
for row in hs.iter_rows(min_row=5, max_row=r, min_col=2, max_col=7):
    for c in row:
        if isinstance(c.value, str) and "{" in c.value:
            c.value = hfix(c.value).replace("{c}", c.column_letter)
# ratios
r += 1
put(hs, f"A{r}", "Key ratios", bold=True)
for j in range(1, 9):
    hs.cell(row=r, column=j).fill = SUB
r += 1
ratios = [
    ("Revenue growth", lambda c, p: f"={c}{hrow['rev']}/{p}{hrow['rev']}-1" if p else None, PCT),
    ("Shipments growth", lambda c, p: f"={c}{hrow['ship']}/{p}{hrow['ship']}-1" if p else None, PCT),
    ("Revenue per car shipped (EUR '000)", lambda c, p: f"={c}{hrow['carrev']}/{c}{hrow['ship']}*1000", NUM1),
    ("EBITDA margin", lambda c, p: f"={c}{hrow['ebitda']}/{c}{hrow['rev']}", PCT),
    ("EBIT margin", lambda c, p: f"={c}{hrow['ebit']}/{c}{hrow['rev']}", PCT),
    ("Effective tax rate", lambda c, p: f"={c}{hrow['tax']}/{c}{hrow['pbt']}", PCT),
    ("D&A / revenue", lambda c, p: f"={c}{hrow['da']}/{c}{hrow['rev']}", PCT),
    ("Capex / revenue", lambda c, p: f"={c}{hrow['capex']}/{c}{hrow['rev']}", PCT),
    ("Capex / D&A", lambda c, p: f"={c}{hrow['capex']}/{c}{hrow['da']}", MULT),
    ("Capitalised R&D / total capex", lambda c, p: f"={c}{hrow['capdev']}/{c}{hrow['capex']}", PCT),
    ("Industrial FCF / net profit (cash conversion)", lambda c, p: f"={c}{hrow['ifcf']}/{c}{hrow['np']}", PCT),
    ("Industrial FCF margin", lambda c, p: f"={c}{hrow['ifcf']}/{c}{hrow['rev']}", PCT),
    ("Net industrial debt / EBITDA", lambda c, p: f"={c}{hrow['nid']}/{c}{hrow['ebitda']}", MULT),
    ("Reinvestment rate: (capex − D&A) / NOPAT", lambda c, p: f"=({c}{hrow['capex']}-{c}{hrow['da']})/({c}{hrow['ebit']}*(1-{c}{hrow['tax']}/{c}{hrow['pbt']}))", PCT),
]
for lab, fn, fmt in ratios:
    put(hs, f"A{r}", lab)
    for j in range(6):
        c = L(2 + j)
        p = L(1 + j) if j in (1, 2, 3, 5) else None  # 9M26 vs 9M25
        f = fn(c, p)
        if f:
            put(hs, f"{c}{r}", f, BLACK, fmt)
    hrow["ratio_" + lab] = r
    r += 1
put(hs, f"A{r+1}", "Note: 9M 2026 growth rates compare with 9M 2025. Net industrial debt excludes the debt of the US financial-services (client financing) arm, which is backed by receivables [1].", font=ITAL)
widths(hs, {"A": 46, "B": 11, "C": 11, "D": 11, "E": 11, "F": 11, "G": 11, "H": 70})
hs.freeze_panes = "B5"

# ---------------------------------------------------------------- Market_Data
ms = wb.create_sheet("Market_Data")
M = CFG["market"]
put(ms, "A1", "Market data and equity bridge at the valuation date", font=TITLE)
header(ms, 3, ["Item", "Value", "Source / note"])
mrow = {}
r = 4
for item in M:
    put(ms, f"A{r}", item["label"], bold=item.get("bold", False))
    v = item["value"]
    if isinstance(v, str) and v.startswith("="):
        c = put(ms, f"B{r}", v, GREEN if "!" in v else BLACK, item.get("fmt", NUM), bold=item.get("bold", False))
    else:
        c = put(ms, f"B{r}", v, BLUE, item.get("fmt", NUM))
    if item.get("key_assumption"):
        c.fill = YEL
    put(ms, f"C{r}", item.get("src", ""), font=ITAL)
    mrow[item["key"]] = r
    r += 1


def mfix(s):
    for k, v in sorted(mrow.items(), key=lambda kv: -len(kv[0])):
        s = s.replace("{m:" + k + "}", f"Market_Data!$B${v}")
    for k, v in hrow.items():
        s = s.replace("{h:" + k + "}", f"Historical!$" + "{COL}" + f"${v}")
    return s

for row in ms.iter_rows(min_row=4, max_row=r, min_col=2, max_col=2):
    for c in row:
        if isinstance(c.value, str) and "{" in c.value:
            v = c.value
            for k, rr in sorted(mrow.items(), key=lambda kv: -len(kv[0])):
                v = v.replace("{m:" + k + "}", f"$B${rr}")
            for k, rr in hrow.items():
                for col in "BCDEFG":
                    v = v.replace("{h:" + k + ":" + col + "}", f"Historical!${col}${rr}")
            c.value = v
            if "Historical!" in v and v.count("!") == 1 and v[1:].startswith("Historical"):
                c.font = GREEN
widths(ms, {"A": 52, "B": 16, "C": 95})


def M_(k):
    return f"Market_Data!$B${mrow[k]}"

# ---------------------------------------------------------------- Beta
bs = wb.create_sheet("Beta")
put(bs, "A1", "Equity beta – 5-year monthly regression (Oct 2021 – 20 Nov 2026)", font=TITLE)
put(bs, "A2", "Prices: Yahoo Finance chart data (RACE.MI adjusted close; ^STOXX = STOXX Europe 600 price index; FTSEMIB.MI), month-end closes, last point = 20 Nov 2026 [6]", font=ITAL)
header(bs, 4, ["Date", "RACE.MI (adj.)", "STOXX 600", "FTSE MIB", "r RACE (log)", "r STOXX", "r MIB"])
import csv
rowsP = list(csv.reader(open(os.path.join(HERE, "..", "data", "prices_monthly.csv"))))[1:]
import datetime as dt
for i, (d, a, b, c) in enumerate(rowsP):
    rr = 5 + i
    y, mth, dd = map(int, d.split("-"))
    put(bs, f"A{rr}", dt.date(y, mth, dd), BLUE, DATE)
    put(bs, f"B{rr}", float(a), BLUE, '0.00')
    put(bs, f"C{rr}", float(b), BLUE, '0.00')
    put(bs, f"D{rr}", float(c), BLUE, '0')
    if i:
        for col, src in zip("EFG", "BCD"):
            put(bs, f"{col}{rr}", f"=LN({src}{rr}/{src}{rr-1})", BLACK, PCT)
last = 4 + len(rowsP)
put(bs, "I4", "Statistic", bold=True)
put(bs, "J4", "vs STOXX 600", bold=True)
put(bs, "K4", "vs FTSE MIB", bold=True)
stats = [("Observations", f"=COUNT(E6:E{last})", f"=COUNT(G6:G{last})", '0'),
         ("Raw beta (SLOPE)", f"=SLOPE(E6:E{last},F6:F{last})", f"=SLOPE(E6:E{last},G6:G{last})", '0.00'),
         ("Correlation", f"=CORREL(E6:E{last},F6:F{last})", f"=CORREL(E6:E{last},G6:G{last})", '0.00'),
         ("R-squared", f"=RSQ(E6:E{last},F6:F{last})", f"=RSQ(E6:E{last},G6:G{last})", '0.00'),
         ("Std. error of beta", f"=STEYX(E6:E{last},F6:F{last})/(STDEV(F6:F{last})*SQRT(J5-1))", f"=STEYX(E6:E{last},G6:G{last})/(STDEV(G6:G{last})*SQRT(K5-1))", '0.00'),
         ("Blume-adjusted beta (0.67·raw + 0.33)", "=0.67*J6+0.33", "=0.67*K6+0.33", '0.00'),
         ("Annualised volatility RACE", f"=STDEV(E6:E{last})*SQRT(12)", "", PCT)]
for i, (a, b, c, fmt) in enumerate(stats):
    put(bs, f"I{5+i}", a)
    put(bs, f"J{5+i}", b, BLACK, fmt)
    if c:
        put(bs, f"K{5+i}", c, BLACK, fmt)
put(bs, "I13", "Interpretation: low R² – Ferrari's returns are dominated by firm-specific news; the beta estimate is imprecise (±2 s.e. shown). A broad European index is used because Ferrari's investors are global/European, not Italian; the FTSE MIB is bank-heavy.", font=ITAL)
widths(bs, {"A": 12, "B": 13, "C": 11, "D": 11, "E": 11, "F": 10, "G": 10, "H": 3, "I": 40, "J": 14, "K": 14})

# ---------------------------------------------------------------- WACC
wc = wb.create_sheet("WACC")
W = CFG["wacc"]
put(wc, "A1", "Cost of capital", font=TITLE)
header(wc, 3, ["Input", "Value", "Source / rationale"])
wrow = {}
r = 4
for item in W:
    put(wc, f"A{r}", item["label"], bold=item.get("bold", False))
    v = item["value"]
    if isinstance(v, str) and v.startswith("="):
        for k, rr in sorted(wrow.items(), key=lambda kv: -len(kv[0])):
            v = v.replace("{w:" + k + "}", f"$B${rr}")
        for k in mrow:
            v = v.replace("{m:" + k + "}", M_(k))
        v = v.replace("$G$DEBT", f"$G${hrow['debt']}").replace("$G$FSND", f"$G${hrow['fsnd']}")
        put(wc, f"B{r}", v, GREEN if v[1:].split("!")[0] in ("Beta", "Market_Data") and v.count("!") == 1 else BLACK, item.get("fmt", PCT2), bold=item.get("bold", False))
    else:
        c = put(wc, f"B{r}", v, BLUE, item.get("fmt", PCT2))
    if item.get("key_assumption"):
        wc[f"B{r}"].fill = YEL
    put(wc, f"C{r}", item.get("src", ""), font=ITAL)
    wrow[item["key"]] = r
    r += 1
widths(wc, {"A": 44, "B": 14, "C": 110})
WACC = f"WACC!$B${wrow['wacc']}"

# ---------------------------------------------------------------- Assumptions
asn = wb.create_sheet("Assumptions")
A = CFG["assumptions"]
years = list(range(2026, 2036))
put(asn, "A1", "Forecast assumptions by scenario (EUR m)", font=TITLE)
put(asn, "A2", "2026E is anchored on Ferrari's upgraded FY2026 guidance (3 Nov 2026) [3]. Blue/yellow cells are judgement – rationale in column M.", font=ITAL)
put(asn, "A4", "Valuation date", bold=True)
put(asn, "B4", dt.date(2026, 11, 20), BLUE, DATE)
put(asn, "A5", "Scenario weights → probability-weighted value", bold=True)
arow = {"valdate": 4}
r = 7
scen_rows = {}
for s in A["scenarios"]:
    name = s["name"]
    header(asn, r, [f"{name} case"] + [f"{y}E" for y in years] + ["", "Rationale"])
    r += 1
    scen_rows[name] = {}
    for drv in s["drivers"]:
        put(asn, f"A{r}", drv["label"])
        for j, v in enumerate(drv["values"]):
            c = put(asn, f"{L(2+j)}{r}", v, BLUE, drv.get("fmt", PCT))
            c.fill = YEL
        put(asn, f"M{r}", drv.get("why", ""), font=ITAL)
        scen_rows[name][drv["key"]] = r
        r += 1
    for lab, key, v, fmt, why in [("Terminal growth (after 2035)", "g", s["g"], PCT, s["g_why"]),
                                  ("Scenario probability", "w", s["weight"], PCT, s.get("w_why", ""))]:
        put(asn, f"A{r}", lab, bold=True)
        c = put(asn, f"B{r}", v, BLUE, fmt)
        c.fill = YEL
        put(asn, f"M{r}", why, font=ITAL)
        scen_rows[name][key] = r
        r += 1
    r += 1
put(asn, f"A{r}", "Common inputs", bold=True)
r += 1
common = A["common"]
for item in common:
    put(asn, f"A{r}", item["label"])
    v = item["value"]
    if isinstance(v, str) and v.startswith("="):
        for k in hrow:
            for col in "BCDEFG":
                v = v.replace("{h:" + k + ":" + col + "}", f"Historical!${col}${hrow[k]}")
        for k, rr in arow.items():
            v = v.replace("{a:" + k + "}", f"$B${rr}")
        put(asn, f"B{r}", v, GREEN if v.count("!") == 1 else BLACK, item.get("fmt", NUM))
    else:
        c = put(asn, f"B{r}", v, BLUE, item.get("fmt", NUM))
        c.fill = YEL
    put(asn, f"M{r}", item.get("src", ""), font=ITAL)
    arow[item["key"]] = r
    r += 1
widths(asn, {"A": 40, **{L(2+j): 9.5 for j in range(10)}, "L": 9.5, "M": 90})
asn.freeze_panes = "B4"

# ---------------------------------------------------------------- DCF
dc = wb.create_sheet("DCF")
put(dc, "A1", "DCF – free cash flow to the firm from industrial activities (EUR m)", font=TITLE)
put(dc, "A2", "FCFF = EBIT×(1−t) + D&A − capex − ΔNWC. Financial-services (client-financing) cash flows and their receivable-backed debt are excluded on both sides (consistent with Ferrari's 'industrial' definitions). Mid-year discounting from the valuation date.", font=ITAL)
VD = f"Assumptions!$B${arow['valdate']}"
summary_top = 4
header(dc, summary_top, ["Summary", "Bear", "Base", "Bull", "Prob.-weighted"])
sum_labels = ["Enterprise value (industrial)", "+ Net industrial cash (adj.)", "− Non-controlling interests", "Equity value", "Diluted shares (m)", "Value per share (€)", "Market price (€)", "Upside / (downside)", "Terminal value as % of EV", "Implied EV/EBITDA 2027E at intrinsic value", "Scenario probability"]
for i, lab in enumerate(sum_labels):
    put(dc, f"A{summary_top+1+i}", lab, bold=lab in ("Value per share (€)", "Upside / (downside)"))
r = summary_top + len(sum_labels) + 3
blocks = {}
for si, s in enumerate(A["scenarios"]):
    name = s["name"]
    sr = scen_rows[name]
    header(dc, r, [f"{name} case"] + ["Stub Q4 2026"] + [f"{y}E" for y in years] + ["Terminal"])
    # columns: B = stub, C..L = 2026E..2035E, M = terminal
    r0 = r + 1
    lines = ["Revenue", "Revenue growth", "EBITDA", "EBITDA margin", "D&A", "EBIT", "EBIT margin", "Tax on EBIT", "NOPAT", "+ D&A", "− Capex", "− Increase in NWC", "FCFF", "Discount period (years)", "Discount factor", "PV of FCFF"]
    R = {lab: r0 + i for i, lab in enumerate(lines)}
    for lab, rr in R.items():
        put(dc, f"A{rr}", lab, bold=lab in ("FCFF", "PV of FCFF", "Revenue"))
    for j, y in enumerate(years):
        c = L(3 + j)          # DCF column
        ac = L(2 + j)         # Assumptions column
        p = L(2 + j)          # previous DCF column
        if y == 2026:
            put(dc, f"{c}{R['Revenue']}", f"=Assumptions!$B${arow['rev26']}", GREEN, NUM)
            put(dc, f"{c}{R['Revenue growth']}", f"={c}{R['Revenue']}/Historical!$E${hrow['rev']}-1", BLACK, PCT)
        else:
            put(dc, f"{c}{R['Revenue']}", f"={p}{R['Revenue']}*(1+{c}{R['Revenue growth']})", BLACK, NUM)
            put(dc, f"{c}{R['Revenue growth']}", f"=Assumptions!{ac}{sr['growth']}", GREEN, PCT)
        put(dc, f"{c}{R['EBITDA margin']}", f"=Assumptions!{ac}{sr['margin']}", GREEN, PCT)
        put(dc, f"{c}{R['EBITDA']}", f"={c}{R['Revenue']}*{c}{R['EBITDA margin']}", BLACK, NUM)
        put(dc, f"{c}{R['D&A']}", f"={c}{R['Revenue']}*Assumptions!{ac}{sr['da']}", BLACK, NUM)
        put(dc, f"{c}{R['EBIT']}", f"={c}{R['EBITDA']}-{c}{R['D&A']}", BLACK, NUM)
        put(dc, f"{c}{R['EBIT margin']}", f"={c}{R['EBIT']}/{c}{R['Revenue']}", BLACK, PCT)
        put(dc, f"{c}{R['Tax on EBIT']}", f"=-{c}{R['EBIT']}*Assumptions!{ac}{sr['tax']}", BLACK, NUM)
        put(dc, f"{c}{R['NOPAT']}", f"={c}{R['EBIT']}+{c}{R['Tax on EBIT']}", BLACK, NUM)
        put(dc, f"{c}{R['+ D&A']}", f"={c}{R['D&A']}", BLACK, NUM)
        put(dc, f"{c}{R['− Capex']}", f"=-{c}{R['Revenue']}*Assumptions!{ac}{sr['capex']}", BLACK, NUM)
        prev_rev = f"Historical!$E${hrow['rev']}" if y == 2026 else f"{p}{R['Revenue']}"
        put(dc, f"{c}{R['− Increase in NWC']}", f"=-({c}{R['Revenue']}-{prev_rev})*Assumptions!{ac}{sr['nwc']}", BLACK, NUM)
        put(dc, f"{c}{R['FCFF']}", f"={c}{R['NOPAT']}+{c}{R['+ D&A']}+{c}{R['− Capex']}+{c}{R['− Increase in NWC']}", BLACK, NUM, bold=True)
        if y >= 2027:
            put(dc, f"{c}{R['Discount period (years)']}", f"=(DATE({y},7,1)-{VD})/365", BLACK, '0.00')
            put(dc, f"{c}{R['Discount factor']}", f"=1/(1+{WACC})^{c}{R['Discount period (years)']}", BLACK, '0.0000')
            put(dc, f"{c}{R['PV of FCFF']}", f"={c}{R['FCFF']}*{c}{R['Discount factor']}", BLACK, NUM, bold=True)
    # stub (column B): remaining Q4 2026 industrial FCF
    put(dc, f"B{R['FCFF']}", f"=Assumptions!$B${arow['stub']}", GREEN, NUM, bold=True)
    put(dc, f"B{R['Discount period (years)']}", f"=(DATE(2026,12,31)-{VD})/365", BLACK, '0.00')
    put(dc, f"B{R['Discount factor']}", f"=1/(1+{WACC})^B{R['Discount period (years)']}", BLACK, '0.0000')
    put(dc, f"B{R['PV of FCFF']}", f"=B{R['FCFF']}*B{R['Discount factor']}", BLACK, NUM, bold=True)
    # 2026E column FCFF shown for reference only (already partly in cash at 30 Sept + stub)
    dc[f"C{R['Discount period (years)']}"] = "n/a"
    dc[f"C{R['Discount period (years)']}"].font = ITAL
    # terminal (column M)
    g = f"Assumptions!$B${sr['g']}"
    put(dc, f"M{R['FCFF']}", f"=L{R['FCFF']}*(1+{g})/({WACC}-{g})", BLACK, NUM, bold=True)
    put(dc, f"M{R['Discount period (years)']}", f"=(DATE(2035,12,31)-{VD})/365", BLACK, '0.00')
    put(dc, f"M{R['Discount factor']}", f"=1/(1+{WACC})^M{R['Discount period (years)']}", BLACK, '0.0000')
    put(dc, f"M{R['PV of FCFF']}", f"=M{R['FCFF']}*M{R['Discount factor']}", BLACK, NUM, bold=True)
    put(dc, f"N{R['FCFF']}", "← Gordon growth TV at end-2035", font=ITAL)
    blocks[name] = R
    # summary column
    col = "BCD"[si]
    s0 = summary_top + 1
    put(dc, f"{col}{s0}", f"=SUM(B{R['PV of FCFF']}:M{R['PV of FCFF']})-C{R['PV of FCFF']}", BLACK, NUM)
    put(dc, f"{col}{s0+1}", f"={M_('netcash_adj')}", GREEN, NUM)
    put(dc, f"{col}{s0+2}", f"=-{M_('nci')}", GREEN, NUM)
    put(dc, f"{col}{s0+3}", f"=SUM({col}{s0}:{col}{s0+2})", BLACK, NUM, bold=True)
    put(dc, f"{col}{s0+4}", f"={M_('dil_shares')}", GREEN, NUM1)
    put(dc, f"{col}{s0+5}", f"={col}{s0+3}/{col}{s0+4}", BLACK, EUR2, bold=True)
    put(dc, f"{col}{s0+6}", f"={M_('price')}", GREEN, EUR2)
    put(dc, f"{col}{s0+7}", f"={col}{s0+5}/{col}{s0+6}-1", BLACK, PCT, bold=True)
    put(dc, f"{col}{s0+8}", f"=M{R['PV of FCFF']}/{col}{s0}", BLACK, PCT)
    put(dc, f"{col}{s0+9}", f"={col}{s0}/D{R['EBITDA']}", BLACK, MULT)
    put(dc, f"{col}{s0+10}", f"=Assumptions!$B${sr['w']}", GREEN, PCT)
    r = r0 + len(lines) + 2
s0 = summary_top + 1
for k in (0, 1, 2, 3, 4):
    put(dc, f"E{s0+k}", f"=SUMPRODUCT(B{s0+k}:D{s0+k},$B${s0+10}:$D${s0+10})" if k != 4 else f"=C{s0+4}", BLACK, NUM if k != 4 else NUM1)
put(dc, f"E{s0+5}", f"=E{s0+3}/E{s0+4}", BLACK, EUR2, bold=True)
put(dc, f"E{s0+6}", f"={M_('price')}", GREEN, EUR2)
put(dc, f"E{s0+7}", f"=E{s0+5}/E{s0+6}-1", BLACK, PCT, bold=True)
put(dc, f"E{s0+10}", f"=SUM(B{s0+10}:D{s0+10})", BLACK, PCT)
put(dc, f"F{s0+10}", "← weights must sum to 100%", font=ITAL)

# reverse DCF on base case
Rb = blocks["Base"]
r += 0
put(dc, f"A{r}", "Reverse DCF – what does the market price imply? (Base-case cash flows 2027–2035 kept)", bold=True)
r += 1
rv = [
    ("Market equity value (price × diluted shares)", f"={M_('price')}*{M_('dil_shares')}", NUM),
    ("Implied enterprise value", f"=B{r}-{M_('netcash_adj')}+{M_('nci')}", NUM),
    ("PV of stub + explicit FCFF 2027–2035 (base)", f"=SUM(B{Rb['PV of FCFF']}:L{Rb['PV of FCFF']})-C{Rb['PV of FCFF']}", NUM),
    ("Required PV of terminal value", f"=B{r+1}-B{r+2}", NUM),
    ("Required terminal value at end-2035", f"=B{r+3}/M{Rb['Discount factor']}", NUM),
    ("Implied perpetual growth after 2035", f"=(B{r+4}*{WACC}-L{Rb['FCFF']})/(B{r+4}+L{Rb['FCFF']})", PCT2),
    ("Terminal value share of market EV", f"=B{r+3}/B{r+1}", PCT),
    ("Implied EV / EBITDA 2026E at market price", f"=B{r+1}/C{Rb['EBITDA']}", MULT),
    ("Implied required WACC with base CF and base g (see Sensitivity)", "see Sensitivity sheet", None),
]
for i, (lab, f, fmt) in enumerate(rv):
    put(dc, f"A{r+i}", lab)
    put(dc, f"B{r+i}", f, BLACK if f.startswith("=") else ITAL, fmt)
dcf_rev_row = r
widths(dc, {"A": 44, "B": 12, **{L(3+j): 10 for j in range(11)}, "N": 30})
dc.freeze_panes = "B5"

# ---------------------------------------------------------------- Sensitivity
se = wb.create_sheet("Sensitivity")
put(se, "A1", "Base case: value per share (€) vs WACC and terminal growth", font=TITLE)
put(se, "A2", "Each cell re-discounts the Base-case FCFF row on the DCF sheet with its own WACC and g (closed-form, no data table).", font=ITAL)
waccs = [0.06, 0.065, 0.07, 0.075, 0.08, 0.085, 0.09]
gs = [0.015, 0.02, 0.025, 0.03, 0.035]
put(se, "A4", "WACC ↓  /  g →", bold=True)
for j, g_ in enumerate(gs):
    put(se, f"{L(2+j)}4", g_, BLUE, PCT)
FC = f"DCF!$D${Rb['FCFF']}:$L${Rb['FCFF']}"
TT = f"DCF!$D${Rb['Discount period (years)']}:$L${Rb['Discount period (years)']}"
for i, w_ in enumerate(waccs):
    rr = 5 + i
    put(se, f"A{rr}", w_, BLUE, PCT)
    for j in range(len(gs)):
        c = L(2 + j)
        f = (f"=(DCF!$B${Rb['FCFF']}/(1+$A{rr})^DCF!$B${Rb['Discount period (years)']}"
             f"+SUMPRODUCT({FC},1/(1+$A{rr})^{TT})"
             f"+DCF!$L${Rb['FCFF']}*(1+{c}$4)/($A{rr}-{c}$4)/(1+$A{rr})^DCF!$M${Rb['Discount period (years)']}"
             f"+{M_('netcash_adj')}-{M_('nci')})/{M_('dil_shares')}")
        put(se, f"{c}{rr}", f, BLACK, EUR2)
put(se, "A13", "Market price (€)", bold=True)
put(se, "B13", f"={M_('price')}", GREEN, EUR2)
put(se, "A14", "Current model WACC", bold=True)
put(se, "B14", f"={WACC}", GREEN, PCT2)
put(se, "A16", "Base case: value per share vs 2030 EBITDA margin shift and revenue growth shift — see AI_Audit for single-driver effects.", font=ITAL)
widths(se, {"A": 22, **{L(2+j): 12 for j in range(5)}})

wb._sheets_cfg = dict(hrow=hrow, mrow=mrow, wrow=wrow, arow=arow, blocks=blocks, scen_rows=scen_rows)

# Peers and AI_Audit are added by extra modules if present
import importlib.util
for mod in ("peers_sheet", "audit_sheet"):
    p = os.path.join(HERE, mod + ".py")
    if os.path.exists(p):
        spec = importlib.util.spec_from_file_location(mod, p)
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        m.build(wb, globals())

wb.properties.creator = ""
wb.properties.lastModifiedBy = ""
wb.save(OUT)
print("saved", OUT)
