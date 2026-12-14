"""Ferrari örnek raporunu (Türkçe) Excel modelinden üretir. Çalıştır: python3 rapor_tr.py
Gerekenler: openpyxl, matplotlib; PDF için Google Chrome."""
import os, subprocess, io, html, re
from openpyxl import load_workbook
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
WB = os.path.join(ROOT, "model", "Ferrari_RACE_model.xlsx")
wb = load_workbook(WB, data_only=True)


def find(ws, label, col="B", start=1):
    for r in range(start, ws.max_row + 1):
        v = ws[f"A{r}"].value
        if isinstance(v, str) and v.startswith(label):
            return ws[f"{col}{r}"].value
    raise KeyError(label)


def row_of(ws, label, start=1):
    for r in range(start, ws.max_row + 1):
        v = ws[f"A{r}"].value
        if isinstance(v, str) and v.startswith(label):
            return r
    raise KeyError(label)


md, hs, wc, dc, se, ps, au, asn, bs = (wb[n] for n in ["Market_Data", "Historical", "WACC", "DCF", "Sensitivity", "Peers", "AI_Audit", "Assumptions", "Beta"])
V = {}
V["price"] = find(md, "Share price")
V["mcap"] = find(md, "Market capitalisation")
V["ev"] = find(md, "Enterprise value")
V["shares"] = find(md, "Diluted shares used")
V["pe25"] = find(md, "P/E 2025A")
V["pe26"] = find(md, "P/E 2026E")
V["eveb26"] = find(md, "EV/EBITDA 2026E")
V["fcfy"] = find(md, "Industrial FCF yield")
V["netcash"] = find(md, "Net industrial cash adjusted")
V["rf"] = find(wc, "Risk-free")
V["beta"] = find(wc, "Equity beta")
V["erp"] = find(wc, "Equity risk premium")
V["ke"] = find(wc, "Cost of equity")
V["dv"] = find(wc, "Debt / (debt")
V["kd"] = find(wc, "Pre-tax cost of debt")
V["wacc"] = find(wc, "WACC")
V["beta_raw"] = bs["J6"].value
V["beta_se"] = bs["J9"].value
V["r2"] = bs["J8"].value
V["beta_mib"] = bs["K6"].value
for k, c in zip(["bear", "base", "bull", "pw"], "BCDE"):
    V[f"v_{k}"] = dc[f"{c}10"].value
    V[f"u_{k}"] = dc[f"{c}12"].value
    V[f"ev_{k}"] = dc[f"{c}5"].value
for k, c in zip(["bear", "base", "bull"], "BCD"):
    V[f"tv_{k}"] = dc[f"{c}13"].value
    V[f"mult_{k}"] = dc[f"{c}14"].value
rr = row_of(dc, "Reverse DCF")
V["impl_g"] = dc[f"B{rr+6}"].value
V["tv_share_mkt"] = dc[f"B{rr+7}"].value
# sensitivity
gs = [se.cell(row=4, column=j).value for j in range(2, 7)]
ws_ = [se.cell(row=i, column=1).value for i in range(5, 12)]
SENS = [[se.cell(row=i, column=j).value for j in range(2, 7)] for i in range(5, 12)]
# peers
pr = row_of(ps, "Median")
V["pe27_med"] = ps[f"N{pr}"].value
V["pe27_her"] = ps[f"N{pr+1}"].value
V["pe27_fer"] = ps[f"N{pr+2}"].value
V["evebit_med"] = ps[f"M{pr}"].value
V["evebit_her"] = ps[f"M{pr+1}"].value
V["evebit_fer"] = ps[f"M{pr+2}"].value
ir = row_of(ps, "P/E FY2027E × consensus")
V["imp_pe_med"] = ps[f"C{ir}"].value
V["imp_pe_her"] = ps[f"D{ir}"].value
V["imp_ebit_med"] = ps[f"C{ir+1}"].value
V["imp_ebit_her"] = ps[f"D{ir+1}"].value
# historical
H = {}
for lab, key in [("Shipments", "ship"), ("Net revenues", "rev"), ("Operating profit", "ebit"), ("EBITDA", "ebitda"), ("Net profit", "np"),
                 ("Capital expenditures", "capex"), ("Industrial free cash flow", "ifcf"), ("Net industrial debt", "nid"), ("Amortisation", "da"),
                 ("Revenue growth", "g"), ("EBITDA margin", "ebm"), ("EBIT margin", "eim"), ("Capex / revenue", "capr"),
                 ("Industrial FCF / net profit", "conv"), ("Revenue per car", "rpc"), ("Effective tax", "etr")]:
    r = row_of(hs, lab)
    H[key] = [hs.cell(row=r, column=c).value for c in range(2, 8)]
# audit
a1 = row_of(au, "Value per share (€)")
V["ai_rep_v8"] = au[f"I{a1}"].value
V["ai_rep_vke"] = au[f"K{a1}"].value
V["ai_rep_eff"] = au[f"K{row_of(au, 'Effect of evidence')}"].value
V["ai_ke"] = au[f"B{row_of(au, 'Cost of equity (CAPM)')}"].value
r = row_of(au, "Industrial FCF CAGR")
V["cagr_ai"], V["cagr_rep"] = au[f"B{r}"].value, au[f"C{r}"].value
r = row_of(au, "Industrial FCF / net profit, 2022")
V["conv22_ai"], V["conv22_rep"] = au[f"B{r}"].value, au[f"C{r}"].value
r = row_of(au, "Average FCF conversion")
V["convavg_ai"], V["convavg_rep"] = au[f"B{r}"].value, au[f"C{r}"].value
r = row_of(au, "Normalised 2026E FCF")
V["norm_fcf"] = au[f"C{r}"].value
r = row_of(au, "FCF yield on market cap")
V["norm_y"], V["guid_y"] = au[f"C{r}"].value, au[f"D{r}"].value
V["entry_ai15"] = au[f"B{row_of(au, 'Entry price with a 15% MoS on AI')}"].value
V["entry_my15"] = au[f"B{row_of(au, 'Entry price with a 15% MoS on this')}"].value
V["entry_vs_v"] = au[f"B{row_of(au, 'Entry midpoint')}"].value

# base-case drivers
bsr = row_of(asn, "Base case")
BASE = {}
for k, lab in [("growth", "Revenue growth"), ("margin", "EBITDA margin"), ("da", "D&A"), ("capex", "Capex"), ("tax", "Tax rate")]:
    r = row_of(asn, lab, start=bsr)
    BASE[k] = [asn.cell(row=r, column=c).value for c in range(2, 12)]
br = row_of(dc, "Base case")
BREV = [dc.cell(row=br + 1, column=c).value for c in range(3, 13)]
BFCF = [dc.cell(row=br + 13, column=c).value for c in range(3, 13)]
BEBITDA = [dc.cell(row=br + 3, column=c).value for c in range(3, 13)]


def e(x, d=0):
    return f"€{x:,.{d}f}"


def p(x, d=1):
    return f"{x*100:.{d}f}%"


def n(x, d=0):
    if x is None:
        return "–"
    s = f"{abs(x):,.{d}f}"
    return f"({s})" if x < 0 else s


def x_(v, d=1):
    return f"{v:.{d}f}x"



# ---------------------------------------------------------------- Türkçe sayı biçimi
def _tr(s):
    return s.replace(",", "\x00").replace(".", ",").replace("\x00", ".")


def n(x, d=0):
    if x is None:
        return "–"
    s = _tr(f"{abs(x):,.{d}f}")
    return f"({s})" if x < 0 else s


def e(x, d=0):
    return ("−" if x < 0 else "") + "€" + _tr(f"{abs(x):,.{d}f}")


def p(x, d=1):
    v = x * 100
    return ("−" if v < 0 else "") + "%" + _tr(f"{abs(v):.{d}f}")


def x_(v, d=1):
    return _tr(f"{v:.{d}f}") + "x"


# ---------------------------------------------------------------- değerleme grafiği
import io
from matplotlib import font_manager
for _f in ["Times New Roman.ttf", "Times New Roman Bold.ttf"]:
    try:
        font_manager.fontManager.addfont("/System/Library/Fonts/Supplemental/" + _f)
    except Exception:
        pass
plt.rcParams["font.family"] = ["Times New Roman", "DejaVu Serif"]
plt.rcParams["svg.fonttype"] = "path"
rows = [
    ("İNA – kötümser (%25)", V["v_bear"], V["v_bear"]),
    ("İNA – baz (%50)", V["v_base"], V["v_base"]),
    ("İNA – iyimser (%25)", V["v_bull"], V["v_bull"]),
    ("İNA duyarlılık (AOSM %6,5–8,0; g %2,0–3,0)", min(SENS[1][1], SENS[4][1], SENS[1][3], SENS[4][3]), max(SENS[1][1], SENS[1][3], SENS[4][1], SENS[4][3])),
    ("Benzerler – F/K 2027T (medyan–Hermès)", V["imp_pe_med"], V["imp_pe_her"]),
    ("Benzerler – FD/FVÖK (medyan–Hermès)", V["imp_ebit_med"], V["imp_ebit_her"]),
]
fig, ax = plt.subplots(figsize=(7.0, 2.15), dpi=200)
for i, (lab, lo, hi) in enumerate(rows[::-1]):
    if hi - lo < 1:
        ax.plot([lo], [i], marker="o", markersize=7, color="#000", markeredgecolor="white", markeredgewidth=1.5, zorder=3)
        ax.text(lo + 6, i, e(lo), va="center", fontsize=7.5)
    else:
        ax.barh(i, hi - lo, left=lo, height=0.42, color="#000", edgecolor="white", linewidth=1)
        ax.text(hi + 6, i, f"{e(lo)}–{n(hi)}", va="center", fontsize=7.5)
ax.set_yticks(range(len(rows))); ax.set_yticklabels([r[0] for r in rows[::-1]], fontsize=7.5)
ax.axvline(V["price"], color="#555", linewidth=1.0, linestyle="--")
ax.text(V["price"] - 4, len(rows) - 0.55, f"Fiyat 20 Kasım 2026: {e(V['price'], 2)}", fontsize=7.5, va="center", ha="right")
ax.axvline(V["v_pw"], color="#666", linewidth=1, linestyle=":")
ax.text(V["v_pw"] - 4, -0.85, f"Olasılık ağırlıklı İNA {e(V['v_pw'])}", fontsize=7, color="#666", ha="right")
ax.set_xlim(150, 430); ax.set_ylim(-1.1, len(rows) - 0.2)
ax.set_xlabel("Hisse başına değer (€)", fontsize=7.5, color="#666")
ax.tick_params(axis="x", labelsize=7, colors="#666"); ax.tick_params(axis="y", length=0)
for s in ["top", "right", "left"]:
    ax.spines[s].set_visible(False)
ax.spines["bottom"].set_color("#ccc"); ax.grid(axis="x", color="#eee", linewidth=0.6); ax.set_axisbelow(True)
fig.tight_layout()
_b = io.StringIO(); fig.savefig(_b, format="svg"); SVG = _b.getvalue(); SVG = SVG[SVG.find("<svg"):]

# ---------------------------------------------------------------- fiyat performansı grafiği
import csv
from datetime import date as _date
import matplotlib.dates as mdates
_rows = list(csv.DictReader(open(os.path.join(ROOT, "data", "prices_monthly.csv"))))
_r = [float(r["RACE.MI_adjclose"]) for r in _rows]; _s = [float(r["STOXX600"]) for r in _rows]
_x = [_date.fromisoformat(r["date"]) for r in _rows]
fig2, ax2 = plt.subplots(figsize=(2.6, 1.55), dpi=200)
ax2.plot(_x, [v / _r[0] * 100 for v in _r], color="#000", linewidth=1.2, label="Ferrari (RACE IM)")
ax2.plot(_x, [v / _s[0] * 100 for v in _s], color="#9aa3ad", linewidth=1.0, label="STOXX Europe 600")
ax2.legend(fontsize=5.6, frameon=False, loc="upper left", handlelength=1.4)
ax2.tick_params(labelsize=5.6, length=2, colors="#333")
for sp in ["top", "right"]:
    ax2.spines[sp].set_visible(False)
for sp in ["left", "bottom"]:
    ax2.spines[sp].set_color("#999"); ax2.spines[sp].set_linewidth(0.5)
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%y")); ax2.grid(axis="y", color="#eee", linewidth=0.4)
fig2.tight_layout(pad=0.3)
_b = io.StringIO(); fig2.savefig(_b, format="svg"); PSVG = _b.getvalue(); PSVG = PSVG[PSVG.find("<svg"):]
PERF = {k: (_r[-1] / _r[-1 - m] - 1, (_r[-1] / _r[-1 - m]) / (_s[-1] / _s[-1 - m]) - 1) for k, m in [("1Y", 12), ("3Y", 36), ("5Y", 60)]}

CSS = """
@page { size: A4; margin: 18mm 16mm 17mm 16mm;
  @top-left { content: "Hisse Araştırması  |  Yatırım Komitesi Notu"; font-family: 'Times New Roman'; font-size: 8pt; vertical-align: bottom; padding-bottom: 2.5mm; border-bottom: 0.5pt solid #000; }
  @top-right { content: "Ferrari N.V. (RACE)  |  20 Kasım 2026"; font-family: 'Times New Roman'; font-size: 8pt; vertical-align: bottom; padding-bottom: 2.5mm; border-bottom: 0.5pt solid #000; }
  @bottom-right { content: counter(page); font-family: 'Times New Roman'; font-size: 8.5pt; vertical-align: top; padding-top: 3mm; }
  @bottom-left { content: "Eğitim amaçlı örnek analizdir, yatırım tavsiyesi değildir."; font-family: 'Times New Roman'; font-size: 7pt; color: #555; vertical-align: top; padding-top: 3mm; }
}
@page :first { @top-left { content: none; border: none; } @top-right { content: none; border: none; } }
body { font-family: 'Times New Roman', Times, serif; font-size: 10.2pt; line-height: 1.28; color: #111; }
.rh { display: flex; justify-content: space-between; font-size: 9pt; font-weight: bold; border-bottom: 1.4pt solid #000; padding-bottom: 2pt; margin-bottom: 7pt; }
.cover { display: flex; gap: 12pt; align-items: flex-start; }
.cover .main { flex: 1 1 auto; } .cover .side { flex: 0 0 168pt; font-size: 8.4pt; }
.co { font-size: 22pt; font-weight: bold; line-height: 1.05; }
.rat { font-size: 12pt; font-weight: bold; margin: 2pt 0 1pt 0; }
.tick { font-size: 8.6pt; color: #444; margin-bottom: 6pt; }
.headline { font-size: 13.5pt; font-weight: bold; font-style: italic; line-height: 1.2; margin: 4pt 0 6pt 0; }
.side .blk { margin-bottom: 7pt; }
.side .bt { font-weight: bold; border-bottom: 0.8pt solid #000; padding-bottom: 1pt; margin-bottom: 2pt; font-size: 8.8pt; }
.side table { font-size: 8.2pt; margin: 0; } .side td { padding: 0.9pt 2pt; border-bottom: 0.3pt dotted #bbb; }
.side tr:last-child td { border-bottom: none; } .side svg { width: 100%; margin: 0; }
h1 { font-size: 16pt; font-weight: bold; margin: 0 0 3pt 0; }
h2 { font-size: 11.5pt; font-weight: bold; margin: 9pt 0 2pt 0; break-after: avoid; page-break-after: avoid; }
h3 { font-size: 10.2pt; font-weight: bold; margin: 6pt 0 1.5pt 0; }
p { margin: 0 0 4.5pt 0; text-align: justify; }
ul { margin: 1pt 0 4.5pt 0; padding-left: 13pt; } li { margin-bottom: 2pt; text-align: justify; }
table { border-collapse: collapse; width: 100%; margin: 2pt 0; font-size: 8.6pt; font-variant-numeric: tabular-nums lining-nums; }
th, td { padding: 1.3pt 4pt; text-align: right; } td { border-bottom: 0.3pt solid #d4d8de; }
th { font-weight: bold; border-top: 0.8pt solid #000; border-bottom: 0.6pt solid #000; }
tr:last-child td { border-bottom: 0.8pt solid #000; } td:first-child, th:first-child { text-align: left; }
tr.sub td { font-style: italic; color: #444; }
.small { font-size: 8pt; color: #333; } .pb { page-break-before: always; } .quote-in { font-style: italic; }
.exhibit { break-inside: avoid; page-break-inside: avoid; margin: 7pt 0 7pt 0; }
.exh-title { font-weight: bold; font-size: 9.4pt; margin-bottom: 1pt; }
.exh-sub { font-size: 8.6pt; font-style: italic; margin-bottom: 1pt; }
.exh-src { font-size: 7.8pt; font-style: italic; color: #333; margin-top: 1.5pt; }
td.hl { background: #ececec; font-weight: bold; } td.mk { outline: 0.8pt solid #000; outline-offset: -1.5pt; }
svg { width: 90%; height: auto; display: block; margin: 0 auto; }
.ai td, .ai th { text-align: left; vertical-align: top; }
"""

# ---------------------------------------------------------------- tablolar
def hist_row(label, key, fmt):
    return f"<tr><td>{label}</td>" + "".join(f"<td>{fmt(v) if v is not None else '–'}</td>" for v in H[key]) + "</tr>"


hist_tbl = ("<table><tr><th>€m</th>" + "".join(f"<th>{c}</th>" for c in ["2022", "2023", "2024", "2025", "9A 2025", "9A 2026"]) + "</tr>"
            + hist_row("Teslimat (adet)", "ship", n)
            + hist_row("Net satışlar", "rev", n)
            + hist_row("  büyüme (9A için yıllık)", "g", p)
            + hist_row("Araç başına gelir (araç ve parça, €bin)", "rpc", lambda v: n(v) if v else "–")
            + hist_row("FAVÖK marjı", "ebm", p)
            + hist_row("FVÖK marjı", "eim", p)
            + hist_row("Yatırım harcaması (aktifleştirilen Ar-Ge dahil)", "capex", n)
            + hist_row("Yatırım harcaması / satışlar", "capr", p)
            + hist_row("Endüstriyel serbest nakit akışı", "ifcf", n)
            + hist_row("Endüstriyel SNA / net kâr", "conv", lambda v: p(v, 0))
            + hist_row("Net endüstriyel borç / (nakit), dönem sonu", "nid", n)
            + "</table>")

yrs = [str(y) + "T" for y in range(2026, 2036)]
sel = [0, 1, 2, 4, 9]
L = "style='text-align:left'"
assum_tbl = (f"<table><tr><th>Baz senaryo</th>" + "".join(f"<th>{yrs[i]}</th>" for i in sel) + f"<th {L}>Dayanak / gerekçe</th></tr>"
    + "<tr><td>Satışlar (€m)</td>" + "".join(f"<td>{n(BREV[i])}</td>" for i in sel) + f"<td {L}>2026 = şirket beklentisi ~€7,65 mlr; 2030 ≈ SPG hedefi €9,0 mlr +%3</td></tr>"
    + "<tr><td>Satış büyümesi</td>" + "".join(f"<td>{p(BASE['growth'][i]) if BASE['growth'][i] is not None else p(BREV[0]/H['rev'][3]-1)}</td>" for i in sel) + f"<td {L}>fiyat/karma/kişiselleştirme; adet bilinçli olarak sabit</td></tr>"
    + "<tr><td>FAVÖK marjı</td>" + "".join(f"<td>{p(BASE['margin'][i])}</td>" for i in sel) + f"<td {L}>SPG: 2030'a kadar ≥%40</td></tr>"
    + "<tr><td>Yatırım harcaması / satışlar</td>" + "".join(f"<td>{p(BASE['capex'][i])}</td>" for i in sel) + f"<td {L}>2023–25 ort. %14,2; SPG 2026–30 ~€4,7 mlr</td></tr>"
    + "<tr><td>Amortisman / satışlar</td>" + "".join(f"<td>{p(BASE['da'][i])}</td>" for i in sel) + f"<td {L}>yeni modellerin üretime girişiyle artar</td></tr>"
    + "<tr><td>FVÖK üzerinden vergi</td>" + "".join(f"<td>{p(BASE['tax'][i])}</td>" for i in sel) + f"<td {L}>Patent Box ile %22,5–23 → 2031'den %24 IRES</td></tr>"
    + "<tr><td>FCFF (€m)</td>" + "".join(f"<td>{n(BFCF[i])}</td>" for i in sel) + f"<td {L}>Σ 2026–30 ≈ {e(sum(BFCF[:5]) / 1000, 1)} mlr; SPG endüstriyel SNA ~€8,0 mlr</td></tr>"
    + "</table>")


def _cls(i, j, v):
    c = []
    if abs(ws_[i] - 0.07) < 1e-9 and abs(gs[j] - 0.025) < 1e-9:
        c.append("hl")
    if v >= V["price"]:
        c.append("mk")
    return f' class="{" ".join(c)}"' if c else ""


sens_tbl = ("<table><tr><th>AOSM \\ uzun vadeli büyüme (g)</th>" + "".join(f"<th>{p(g)}</th>" for g in gs) + "</tr>"
            + "".join("<tr><td>" + p(w) + "</td>" + "".join(f"<td{_cls(i, j, v)}>{e(v)}</td>" for j, v in enumerate(SENS[i])) + "</tr>" for i, w in enumerate(ws_) if i <= 4)
            + "</table>")
peer_tbl = ("<table><tr><th>Çarpan (20 Kasım 2026 fiyatlarıyla)</th><th>Ferrari</th><th>Hermès</th><th>Lüks medyanı*</th><th>Ferrari için ima edilen değer / hisse</th></tr>"
            + f"<tr><td>2027T konsensüs HBK ile F/K</td><td>{x_(V['pe27_fer'])}</td><td>{x_(V['pe27_her'])}</td><td>{x_(V['pe27_med'])}</td><td>{e(V['imp_pe_med'])} – {e(V['imp_pe_her'])}</td></tr>"
            + f"<tr><td>FD / FVÖK, son 12 ay</td><td>{x_(V['evebit_fer'])}</td><td>{x_(V['evebit_her'])}</td><td>{x_(V['evebit_med'])}</td><td>{e(V['imp_ebit_med'])} – {e(V['imp_ebit_her'])}</td></tr>"
            + "</table>")
dcf_tbl = ("<table><tr><th>€m</th><th>Kötümser (%25)</th><th>Baz (%50)</th><th>İyimser (%25)</th><th>Olasılık ağırlıklı</th></tr>"
    + f"<tr><td>Firma değeri (endüstriyel)</td><td>{n(V['ev_bear'])}</td><td>{n(V['ev_base'])}</td><td>{n(V['ev_bull'])}</td><td>{n(V['ev_pw'])}</td></tr>"
    + f"<tr><td><b>Hisse başına değer</b></td><td>{e(V['v_bear'])}</td><td>{e(V['v_base'])}</td><td>{e(V['v_bull'])}</td><td class='hl'>{e(V['v_pw'])}</td></tr>"
    + f"<tr><td>{e(V['price'], 2)} fiyata göre potansiyel</td><td>{p(V['u_bear'],0)}</td><td>{p(V['u_base'],0)}</td><td>{p(V['u_bull'],0)}</td><td class='hl'>{p(V['u_pw'],0)}</td></tr>"
    + f"<tr><td>Uç değerin firma değerindeki payı</td><td>{p(V['tv_bear'],0)}</td><td>{p(V['tv_base'],0)}</td><td>{p(V['tv_bull'],0)}</td><td></td></tr>"
    + f"<tr><td>İçsel değerde ima edilen FD/FAVÖK 2027T</td><td>{x_(V['mult_bear'])}</td><td>{x_(V['mult_base'])}</td><td>{x_(V['mult_bull'])}</td><td></td></tr>"
    + "</table>")


def exhibit(num, title, sub, body, src):
    return (f'<div class="exhibit"><div class="exh-title">Şekil {num}: {title}</div>'
            f'<div class="exh-sub">{sub}</div>{body}<div class="exh-src">Kaynak: {src}</div></div>')


_eps = [hs.cell(row=row_of(hs, "Diluted EPS"), column=c).value for c in range(2, 6)]
_rev = H["rev"][1:4] + BREV[0:3]
_ebd = [H["rev"][i] * H["ebm"][i] for i in (1, 2, 3)] + BEBITDA[0:3]
_fcf = H["ifcf"][1:4] + BFCF[0:3]
_epsr = _eps[1:4] + [9.85, 11.12, None]


def _row(lab, vals, f, cls=""):
    return f"<tr{cls}><td>{lab}</td>" + "".join(f"<td>{'–' if v is None else f(v)}</td>" for v in vals) + "</tr>"


sum_tbl = ("<table><tr><th>Aralık sonu (€m)</th>" + "".join(f"<th>{c}</th>" for c in ["2023G", "2024G", "2025G", "2026T", "2027T", "2028T"]) + "</tr>"
    + _row("Net satışlar", _rev, n)
    + _row("büyüme", [_rev[0] / H["rev"][0] - 1] + [_rev[i] / _rev[i - 1] - 1 for i in range(1, 6)], p, ' class="sub"')
    + _row("FAVÖK", _ebd, n)
    + _row("marj", [_ebd[i] / _rev[i] for i in range(6)], p, ' class="sub"')
    + _row("Seyreltilmiş HBK (€)", _epsr, lambda v: _tr(f"{v:.2f}"))
    + _row("Endüstriyel SNA (G) / FCFF (T)", _fcf, n)
    + _row("F/K (x)", [V["price"] / v if v else None for v in _epsr], x_)
    + _row("FD/FAVÖK (x)", [V["ev"] / v for v in _ebd], x_)
    + _row("SNA getirisi", [v / V["mcap"] for v in _fcf], p)
    + "</table>")
kd = [("Öneri", "<b>Kaçın (Avoid)</b>"), ("Fiyat, 20 Kasım 2026", e(V['price'], 2)), ("İNA değeri (olasılık ağırlıklı)", e(V['v_pw'])),
      ("Potansiyel", p(V['u_pw'], 0)), ("Giriş seviyesi (%15 marj)", e(V['entry_my15']) + " altı"),
      ("Piyasa değeri", e(V['mcap'] / 1000, 1) + " mlr"), ("Firma değeri (endüstriyel)", e(V['ev'] / 1000, 1) + " mlr"),
      ("Seyreltilmiş hisse", _tr(f"{V['shares']:.1f}") + " mn"), ("AOSM", p(V['wacc'], 2)), ("Borsa", "Euronext Milan, NYSE")]
kd_tbl = "<table>" + "".join(f"<tr><td>{a}</td><td>{b}</td></tr>" for a, b in kd) + "</table>"
perf_tbl = ("<table><tr><td></td><td><b>1Y</b></td><td><b>3Y</b></td><td><b>5Y</b></td></tr>"
    + "<tr><td>Mutlak</td>" + "".join(f"<td>{p(PERF[k][0], 0)}</td>" for k in ("1Y", "3Y", "5Y")) + "</tr>"
    + "<tr><td>STOXX 600'e göre</td>" + "".join(f"<td>{p(PERF[k][1], 0)}</td>" for k in ("1Y", "3Y", "5Y")) + "</tr></table>")

PR = e(V['price'], 2)

memo = f"""
<div class="rh"><span>Hisse Araştırması &nbsp;|&nbsp; Yatırım Komitesi Notu</span><span>20 Kasım 2026</span></div>
<div class="cover"><div class="main">
<div class="co">Ferrari N.V.</div>
<div class="rat">Kaçın (Avoid)</div>
<div class="tick">RACE IM, RACE US &nbsp;·&nbsp; Lüks tüketim ve otomotiv &nbsp;·&nbsp; Fiyat {PR}</div>
<div class="headline">Mükemmel bir şirket, yanlış bir fiyat</div>
<p><b>Yönetici özeti ve öneri: Kaçın, yeni pozisyon açılmamalı.</b> Fonun Ferrari hissesini bugünkü fiyattan almamasını öneriyorum. Ferrari çok kaliteli bir şirket. Yılda yaklaşık 13.600 aracı bilinçli olarak talebin altında satıyor ve büyümesini çoğunlukla fiyat artışı, daha zengin model karması ve kişiselleştirmeden sağlıyor. Bu da %39 FAVÖK marjı ve endüstriyel işte net nakit pozisyonu getiriyor. Sorun fiyatta. {PR} fiyatla hisse, 2026 tahmini HBK'nın (şirket beklentisi) {x_(V['pe26'])} katından, {x_(V['eveb26'])} FD/FAVÖK'ten ve {p(V['fcfy'])} endüstriyel serbest nakit akışı getirisiyle işlem görüyor. %{_tr(f"{V['wacc']*100:.2f}")} ağırlıklı ortalama sermaye maliyetiyle (AOSM) yaptığım indirgenmiş nakit akışı (İNA) analizi hisse başına {e(V['v_bear'])} (kötümser), {e(V['v_base'])} (baz) ve {e(V['v_bull'])} (iyimser) değer veriyor. Olasılık ağırlıklı değer <b>{e(V['v_pw'])}, yani piyasa fiyatının {p(-V['u_pw'],0)} altında</b>; iyimser senaryo bile fiyata ulaşmıyor. {e(V['price'])} fiyatı haklı çıkarmak için piyasanın 2035 sonrasında sonsuza kadar yılda {p(V['impl_g'])} büyüme (bu, {p(V['rf'],2)} risksiz faizin üstünde) ya da yaklaşık %6 AOSM varsayması gerekiyor. Benzer şirket çarpanları da benzer bir aralık veriyor ({e(V['imp_ebit_med'])}–{n(V['imp_pe_her'])}). Hisseye ancak yaklaşık {e(V['entry_my15'])} altında (değerime göre %15 iskonto) ya da Ferrari birkaç yıl boyunca yılda %7–8 satış büyümesi ve %42 civarı marj gösterirse yeniden bakarım.</p>
<h2>İş modeli, rekabet konumu ve değer belirleyicileri</h2>
<p>Ferrari'nin üç gelir kaynağı var. 2025'te araçlar ve yedek parçalar €6,0 mlr (€7,15 mlr satışın %84'ü), sponsorluk, ticari ve marka gelirleri (Formula 1, lifestyle, lisanslama) €0,82 mlr (+%22), diğer faaliyetler (çoğunlukla ABD'de müşteri finansmanı, motor kiralama ve Mugello pisti) €0,32 mlr getirdi [1]. Modelin temel özelliği üretimin talebin altında tutulması. Teslimatlar 2023'ten beri 13,6–13,8 bin adette sabit ve sipariş defteri artık 2028'e uzanıyor [3]. Büyüme bu yüzden adetten değil fiyat, karma ve kişiselleştirmeden geliyor. Araç başına gelir (araç ve parça) 2024'te €417 binden 2025'te €440 bine ve 2026'nın ilk dokuz ayında €469 bine çıktı (yıllık +%9) [1][3].</p>
</div>
<div class="side">
<div class="blk"><div class="bt">Temel veriler</div>{kd_tbl}</div>
<div class="blk"><div class="bt">Fiyat performansı (100'e endeksli)</div>{PSVG}{perf_tbl}<div class="small"><i>Kaynak: Yahoo Finance ay sonu kapanışları, Ekim 2021 – 20 Kasım 2026 [4][6].</i></div></div>
</div></div>
<div class="exhibit"><div class="exh-title">Ferrari: finansal özet ve {PR} fiyatla değerleme</div>{sum_tbl}
<div class="exh-src">Kaynak: Ferrari sonuç bültenleri [1][2][3]; G = gerçekleşen, T = baz senaryo tahminim; HBK hariç: 2026T şirket beklentisi [3], 2027T analist konsensüsü [9]. Çarpanlar 20 Kasım 2026 fiyatı ve endüstriyel firma değeriyle.</div></div>
<p>Rekabet avantajı markadan ve kıtlıktan, yalnızca maliyet değil sponsorluk geliri de getiren Formula 1'den ve uzun bekleme listeleri olan çok varlıklı bir müşteri tabanından geliyor. Ferrari tahsisleri bölgeler arasında da kaydırabiliyor: 2026'nın ilk dokuz ayında Çin, Hong Kong ve Tayvan'a teslimatlar 176 adet düştü ama bu diğer bölgelerle telafi edildi [3]. Bence ana değer belirleyicileri (1) araç başına fiyat ve karma, (2) FAVÖK marjı, (3) sermaye yoğunluğu (yatırım harcaması satışların %13–15'i ve bunun yaklaşık %45'i aktifleştirilen Ar-Ge) ve (4) iskonto oranı, çünkü değerin yaklaşık üçte ikisi uç değerde.</p>
<p>Uzun vadeli riskler şunlar: adet, SUV ya da lifestyle ürünleri fazla büyürse markanın sulanması; ilk tam elektrikli model Luce'un henüz kendini kanıtlamamış olması ve 2025 Sermaye Piyasası Günü'nde (SPG) elektrikli araç hedefinin zaten düşürülmüş olması; çok varlıklı müşterilere bağımlılık ve zayıflayan Çin; 2025–26'da olumsuz etkisi görülen ABD gümrük vergileri ve USD/JPY kuru [1][3]; ve vergi oranını yasal %24 yerine %22,5–23'te tutan Patent Box. Yeni bir yatırımcı için ise en büyük risk değerlemenin kendisi. Hisse Ekim 2025 SPG'sinden sonra sert düştü ve HBK aynı dönemde artmasına rağmen fiyat €441'den (Şubat 2025 sonu) €363'e geriledi.</p>
<h2>Güçlü büyüme, ama marj artışının çoğu geride kaldı</h2>
{exhibit(1, "Satışlar 2022–25'te yılda yaklaşık %12 büyüdü, teslimatlar ise neredeyse sabit kaldı", "Ferrari temel finansalları, aksi belirtilmedikçe €m (raporlanan rakamlar)", hist_tbl, "Ferrari 2023, 2025 ve 2026 3. çeyrek sonuç bültenleri [1][2][3]; oranlar benim hesaplamam (Excel sayfası <i>Historical</i>). Net endüstriyel borç, müşteri alacaklarıyla desteklenen finansal hizmetler borcunu içermez.")}
<ul>
<li>Satışlar 2022–25'te yılda %11,9 büyüdü, adet ise toplamda yalnızca yaklaşık %1 arttı. Büyüme yavaşlıyor: 2025'te +%7,0, 2026'nın ilk dokuz ayında +%6,3.</li>
<li>FAVÖK marjı %34,8'den %38,8'e çıktı (2022–25) ve 2026'nın ilk dokuz ayında %39,2'ye ulaştı. FVÖK marjı %24,1'den %30,2'ye yükseldi. Marj iyileşmesinin çoğu muhtemelen geride kaldı, çünkü 2030 SPG hedefi yalnızca en az %40 FAVÖK ve en az %30 FVÖK marjı.</li>
<li>Endüstriyel serbest nakit akışı €758 milyondan €1.538 milyona ikiye katlandı ve nakit dönüşümü net kârın %81'inden %96'sına çıktı; bunda 2025–26'daki F80 avansları ve işletme sermayesinin de payı var. Yatırım harcaması bir lüks şirketi için yüksek (amortismanın yaklaşık 1,4 katı). Ferrari her yıl hissedarlara €1,3 milyardan fazla dağıtmasına rağmen endüstriyel bilanço €207 milyon net borçtan Eylül 2026'da €219 milyon net nakde geçti.</li>
</ul>
<h2>Tahmin: Ferrari 2030 planını biraz aşıyor</h2>
<p>2026–2035 yıllarını tek tek tahmin ettim. Başlangıç noktası, yükseltilen 2026 beklentisi (yaklaşık €7,65 mlr satış, en az €3,0 mlr FAVÖK) ve Ekim 2025 SPG'sindeki 2030 hedefleri: yaklaşık €9,0 mlr satış, en az %40 FAVÖK marjı, 2026–30 toplamında yaklaşık €4,7 mlr yatırım harcaması ve yaklaşık €8,0 mlr endüstriyel serbest nakit akışı [3][8]. Baz senaryoda, geçmişte de yaptığı gibi Ferrari'nin planını biraz aşmasına izin verdim.</p>
{exhibit(2, "Baz senaryoda Ferrari 2030 hedeflerine ulaşıyor ve biraz daha hızlı büyüyor", "Baz senaryo tahmin varsayımları ve firmaya serbest nakit akışı (FCFF), 2026T–2035T", assum_tbl, "kendi varsayımlarım (Excel sayfası <i>Assumptions</i>); dayanaklar 2026 3. çeyrek beklentisi [3] ve 2025 Sermaye Piyasası Günü [8].")}
<p>İki senaryo daha kullandım. <i>Kötümser senaryoda (%25)</i> satışlar yılda %3 büyüyor (2030'da yaklaşık €8,6 mlr), FAVÖK marjı %37,5'e geriliyor, vergi oranı 2027'den itibaren %24 ve g = %2,0. <i>İyimser senaryoda (%25)</i> büyüme %8'den başlayıp %4'e iniyor (2030'da yaklaşık €10,1 mlr), marj %42'ye ulaşıyor, Patent Box sürüyor ve g = %3,0. Tüm senaryolarda işletme sermayesi satış artışının %5'i kadar artıyor. Serbest nakit akışı, endüstriyel işin firmaya serbest nakit akışı: FVÖK×(1−v) + amortisman − yatırım harcaması − ΔİS. Finansal hizmetleri her iki tarafta da dışarıda bırakıyorum: hem nakit akışlarını hem de müşteri alacaklarıyla desteklenen borcunu.</p>
<h2>Sermaye maliyeti: AOSM %{_tr(f"{V['wacc']*100:.2f}")}</h2>
<p>Özkaynak maliyetini SVFM (CAPM) ile hesapladım. Risksiz faiz {p(V['rf'],2)}: ECB'nin 20 Kasım 2026 için yayımladığı 10 yıllık euro bölgesi AAA spot getirisi [5]. Beta için beş yıllık aylık RACE getirilerini STOXX Europe 600'e karşı kendim regresyonla hesapladım. Bu, {_tr(f"{V['beta_raw']:.2f}")} ham beta, Blume düzeltmesinden sonra {_tr(f"{V['beta']:.2f}")} veriyor. Hisse risk primi için Damodaran'ın Ocak 2026 ima edilen primini, {p(V['erp'],2)} kullandım [7]. Ferrari küresel satış yaptığı ve ana şirket Hollandalı olduğu için ülke risk primi eklemedim. Özkaynak maliyeti böylece <b>{p(V['ke'],2)}</b>. Endüstriyel borç piyasa değerinin yalnızca {p(V['dv'])}'si (vergi öncesi maliyet {p(V['kd'],1)}), bu yüzden <b>AOSM {p(V['wacc'],2)}</b>, özkaynak maliyetine çok yakın.</p>
<p>Bu tahminin bazı sınırları var. Beta çok kesin değil (standart hata {_tr(f"{V['beta_se']:.2f}")}, R² {_tr(f"{V['r2']:.2f}")}) ve FTSE MIB'e karşı yalnızca {_tr(f"{V['beta_mib']:.2f}")}. Düşük beta, yüksek değerlemeli ve uzun vadeli bir hissenin riskini tam yansıtmıyor. Damodaran'ın aylık risk primi değerleme tarihi civarında %4,2 ile %4,6 arasındaydı; bu AOSM'yi yaklaşık ±0,4 puan oynatır. Şekil 4 bu yüzden %6,0 ile %8,0 arasındaki AOSM'leri gösteriyor.</p>
<h2>Değerleme: bütün yöntemler hisse fiyatının altında</h2>
{exhibit(3, "İyimser senaryo bile bugünkü hisse fiyatının altında", "Senaryolara göre İNA sonuçları, aksi belirtilmedikçe €m (endüstriyel FCFF, yıl ortası iskonto, AOSM " + p(V['wacc'],2) + ")", dcf_tbl, "kendi modelim (Excel sayfası <i>DCF</i>). Özkaynak köprüsü: Ekim geri alımları sonrası " + e(V['netcash']) + " m net endüstriyel nakit, azınlık payları düşüldü, " + _tr(f"{V['shares']:.1f}") + " m seyreltilmiş hisse.")}
<p>Piyasa fiyatının neyi ima ettiğini görmek için ters İNA yaptım. Baz senaryonun 2035'e kadarki nakit akışlarını korursam, {PR} fiyat uç değerin firma değerinin {p(V['tv_share_mkt'],0)}'ini oluşturmasını ve sonsuza kadar <b>{p(V['impl_g'])}</b> büyümeyi gerektiriyor. Bu risksiz faizin üstünde ve kendi üretimini sınırlayan bir şirket için inandırıcı değil. Başka bir deyişle fiyat ancak yaklaşık %6 AOSM ve %3 g ile tutuyor (Şekil 4).</p>
{exhibit(4, "Hisse fiyatına ancak yaklaşık %6 AOSM ve %3 uç büyümeyle ulaşılıyor", "AOSM ve uzun vadeli büyümeye göre baz senaryo hisse başına değer (€)", sens_tbl, "kendi modelim (Excel sayfası <i>Sensitivity</i>). Gri: model AOSM'sine (" + p(V['wacc'],2) + ") ve baz g'ye (%2,5) en yakın nokta. Çerçeveli: " + PR + " piyasa fiyatına eşit ya da üstündeki değerler.")}
<p>Çapraz kontrol olarak Ferrari'yi halka açık lüks şirketlerle karşılaştırdım. Ferrari hem ileriye dönük F/K'da hem FD/FVÖK'te Hermès'in üstünde işlem görüyor. Hermès'i en yakın karşılaştırma olarak görüyorum çünkü o da kıtlık modeli kullanıyor; ama marjları daha yüksek, net nakdi daha fazla ve sermaye ihtiyacı daha düşük. Bu yüzden Ferrari'nin uzun vadede Hermès'in üstünde işlem görmesini beklemem. Benzer şirket çarpanları hisse başına {e(V['imp_ebit_med'])}–{n(V['imp_pe_her'])} veriyor; bu İNA ile uyumlu.</p>
{exhibit(5, "Ferrari hem ileriye dönük F/K'da hem FD/FVÖK'te Hermès'in üstünde", "Ferrari ve halka açık lüks şirketlerin 20 Kasım 2026 fiyatlarıyla çarpanları", peer_tbl, "*Hermès, Brunello Cucinelli, Moncler, LVMH. stockanalysis.com (S&amp;P Global konsensüsü, RACE için 18 analist) [9]; 11 Aralık 2026 çarpanları 20 Kasım 2026 kapanış fiyatlarına göre yeniden ölçeklendi (Excel sayfası <i>Peers</i>).")}
{exhibit(6, "Bütün değerleme yöntemleri " + e(V['price']) + " hisse fiyatının altında", "Yönteme göre hisse başına değer (€) ve 20 Kasım 2026 piyasa fiyatı", SVG, "Şekil 3–5.")}
<h2>Öneri, katalizörler ve görüşümü ne değiştirir</h2>
<p>Önerim yeni para için <b>KAÇIN</b>. Bunun nedeni Ferrari'nin kötü bir şirket olması değil; kalitesinin çok yüksek olduğunu düşünüyorum. Nedeni fiyat: {PR} fiyatla yatırımcılar yönetimin kendisinin beklediğinden daha fazla büyüme için ödeme yapıyor. Baz senaryoda beklenen getiri {p(V['ke'],1)} özkaynak maliyetinin altında ve hisse yalnızca Hermès'in ileriye dönük F/K'sına gerilese bile kayıp yaklaşık %20 olur. Hisseye zaten sahip olan yatırımcılar için pozisyonu artırmak yerine azaltmayı tercih ederim.</p>
<ul>
<li><b>Katalizörler:</b> 2026 sonuçları ve 2027 beklentisi (Şubat 2027), 2027'de Luce teslimatları ve siparişleri, ABD gümrük vergisi kararları, Çin talebi ve €3,5 mlr'lık geri alım programının hızı (geri alımlar yalnızca hisse içsel değerin altında alınırsa değer yaratır).</li>
<li><b>Beni haksız çıkarabilecekler:</b> konsensüs 2027 için zaten %8,2 satış büyümesi bekliyor, bu benim %5,5'lik baz senaryomun üstünde, ve Ferrari beklentilerini defalarca aştı. Daha düşük faizler de yardımcı olur: %6,5 AOSM ve %3 g ile baz değer {e(SENS[1][3])}.</li>
<li><b>Görüşümü olumluya çevirecekler:</b> sipariş defteri ve marjlar güçlü kalırken fiyatın yaklaşık {e(V['entry_my15'])} altına düşmesi ya da 2–3 yıl boyunca en az %7 yıllık satış büyümesi ve en az %42 FAVÖK marjı (iyimser senaryo, {e(V['v_bull'])}).</li>
<li><b>Daha olumsuz olmamı sağlayacaklar:</b> araç başına gelirin düşmesi, iptaller ya da kısalan bekleme listeleri, zayıf bir elektrikli araç lansmanı ya da Ferrari'nin fiyatlara yansıtamayacağı daha yüksek bir vergi oranı.</li>
</ul>
<p class="small">Kaynaklar: [1] Ferrari 2025 sonuç bülteni (10 Şubat 2026); [2] 2023 sonuç bülteni (1 Şubat 2024); [3] 2026 3. çeyrek sonuç bülteni, Form 6-K (3 Kasım 2026); [4] Yahoo Finance RACE.MI fiyatları; [5] ECB getiri eğrisi; [6] Yahoo Finance endeks verileri; [7] Damodaran ima edilen hisse risk primi (Ocak 2026); [8] Ferrari SPG 2030 hedefleri, Form 6-K (9 Ekim 2025); [9] stockanalysis.com konsensüs ve benzer şirket verileri. Tüm linkler Excel modelinin README sayfasında.</p>
"""

audit = f"""
<div class="pb"></div>
<div class="tick" style="font-weight:bold;color:#000">Yapay zekâ denetimi</div>
<h1>İlk Yapay Zekâ Raporundaki Üç Önemli Hata</h1>
<p>İlk yapay zekâ raporu (Claude Opus 5.5; değiştirilmemiş İngilizce metni <i>A_AI_initial/initial_response.md</i> dosyasında) yaklaşık €232 baz değerle <b>TUT (Hold)</b> öneriyor. Hesaplarının çoğu tutarlı. İndirgenmiş nakit akışı modelini Excel'de yeniden kurdum (sayfa <i>AI_Audit</i>) ve {e(V['ai_rep_v8'])} buldum; fark %4'ün içinde. Ters İNA'sı da (yaklaşık %11,5 satış büyümesi gerekiyor) kabaca doğru, ben %12,4 buluyorum. Sorunlar girdilerde, bir geçmiş rakamda ve önerinin değerlemeden nasıl çıktığında. Alıntılar İngilizceden çevrilmiştir.</p>
<h3>Hata 1: Özkaynak maliyeti kaynaksız bir risk primi ve betaya dayanıyor (değerleme)</h3>
<p><b>(a) Yapay zekânın iddiası (§7):</b> <span class="quote-in">"Hisse risk primi %5,0 – standart gelişmiş piyasa varsayımı (tahmin)"; "Beta 0,95 – piyasanın altında uzun vadeli kaldıraçlı beta… (tahmin)"; "Özkaynak maliyeti ≈%8,0".</span></p>
<p><b>(b) Neden önemli:</b> Ferrari'nin değerinin yaklaşık üçte ikisi uç değerde, bu yüzden sonucu en çok iskonto oranı etkiliyor. <b>(c) Kanıt:</b> yapay zekâ iki rakam için de kaynak vermiyor. Damodaran'ın ima edilen risk primi Ocak 2026'da %4,23, değerleme tarihi civarında %4,2 ile %4,6 arasındaydı [7]. Kendi beş yıllık regresyonum {_tr(f"{V['beta_raw']:.2f}")} beta veriyor (Blume düzeltmesiyle {_tr(f"{V['beta']:.2f}")}). Yapay zekânın kendi risksiz faiziyle özkaynak maliyeti {p(V['ai_ke'],2)} yerine {p(V['ke'],2)} oluyor. <b>(d) Etki:</b> yapay zekânın kendi nakit akışlarını {p(V['ke'],2)} ile indirgersem baz değeri {e(V['ai_rep_v8'])}'den <b>{e(V['ai_rep_vke'])}'ye (+{p(V['ai_rep_eff'],0)[1:]})</b> çıkıyor. Yapay zekâ bu yüksek iskonto oranını %3,36 risksiz faize yakın, oldukça cömert bir %3,0 uç büyümeyle birleştiriyor; iki tercih kısmen birbirini götürüyor. Hissenin pahalı olduğu sonucu değişmiyor, çünkü düzeltilmiş değer hâlâ fiyatın yaklaşık %27 altında; ama yapay zekânın rakamları göründüğü kadar kesin değil.</p>
<h3>Hata 2: 2022 rakamları yanlış ve bu serbest nakit akışı eğilimini değiştiriyor (finansal analiz)</h3>
<p><b>(a) Yapay zekânın iddiası (§3 tablo, 2022 sütunu):</b> <span class="quote-in">"Endüstriyel SNA ~920", "FAVÖK 1.769", "Yatırım harcaması ~810"</span> ve §5'te <span class="quote-in">"2025'te ≈%96"</span> nakit dönüşümü.</p>
<p><b>(b) Neden önemli:</b> değer yatırımcısı normal, tekrarlanabilir serbest nakit akışını değerlemeli; bu yüzden nakit dönüşümünün geçmişi SNA varsayımı için önemli. <b>(c) Kanıt:</b> Ferrari'nin 2023 bülteni 2022 endüstriyel SNA'yı <b>€758 milyon</b> (işletme nakit akışı €1.403 m eksi yatırım harcaması €806 m, artı finansal hizmetlerin €161 m çıkışı) ve FAVÖK'ü €1.773 m olarak veriyor [2]. Yapay zekânın SNA rakamı %21 fazla. <b>(d) Etki:</b> 2022 nakit dönüşümü {p(V['conv22_ai'],0)} değil {p(V['conv22_rep'],0)}; SNA 2022–25'te yılda {p(V['cagr_ai'])} değil {p(V['cagr_rep'])} büyüdü. 2022–25 ortalama dönüşüm {p(V['convavg_rep'],0)}. Yani 2025'teki %96 normal bir seviye değil, F80 avansları ve işletme sermayesiyle desteklenen yakın tarihli bir zirve. Ortalama dönüşümle normalleştirilmiş 2026 SNA yaklaşık {e(V['norm_fcf'])} m; bu da {p(V['guid_y'],1)} yerine {p(V['norm_y'],1)} SNA getirisi demek. Sürdürülebilir nakit akışına göre hisse, yapay zekânın gösterdiğinden de pahalı.</p>
<h3>Hata 3: Güvenlik marjı, giriş fiyatı ve öneri yapay zekânın kendi değerlemesinden çıkmıyor (değerleme / karar)</h3>
<p><b>(a) Yapay zekânın iddiası (§1, §10):</b> <span class="quote-in">"Baz senaryoya göre güvenlik marjı −%58 (fiyat değerin ≈%58 üstünde)"; "yaklaşık €250–260 giriş bölgesi"; "Öneri: TUT (yeni pozisyon açma…)".</span></p>
<p><b>(b) Neden önemli:</b> komite bugünkü fiyattan yeni para yatırıp yatırmayacağına karar vermeli ve güvenlik marjı fiyatın değere göre iskontosudur. <b>(c) Kanıt:</b> birincisi, −%58 fiyatın değer üzerindeki primi (F/D − 1). Güvenlik marjı D/F − 1 = −%37; yapay zekâ bunu ancak sonra söylüyor. İkincisi, önerilen giriş bölgesinin ortası (€255) yapay zekânın kendi olasılık ağırlıklı değeri olan €230'un {p(V['entry_vs_v'],0)} üstünde; orada almak negatif güvenlik marjı demek. %15 güvenlik marjıyla giriş fiyatı yapay zekânın değerine göre yaklaşık {e(V['entry_ai15'])} (benimkine göre {e(V['entry_my15'])}) olmalı. Üçüncüsü, yapay zekânın kendi iç getiri oranları (%5,1–7,2) bütün senaryolarda %8 özkaynak maliyetinin altında; bu yeni para için <b>Kaçın</b>'ı destekler. "Tut" başka bir soruya, mevcut yatırımcının satıp satmaması sorusuna cevap. <b>(d) Etki:</b> fon yapay zekânın giriş kuralına uysaydı, yapay zekânın kendi değerlemesinin desteklediği fiyattan yaklaşık %30 pahalıya alırdı (€255'e karşı €196).</p>
<p class="small"><b>Diğer gözlemler (sayılmadı):</b> (a) Yapay zekâ "Ferrari 2026 şampiyonasını ikinci bitirdi" diyor. 20 Kasım 2026'da sezon henüz bitmemişti ve 3. çeyrek bülteni ikinciliği yalnızca beklentinin bir <i>varsayımı</i> olarak veriyor [3]; bu, istenmediği halde olgu ile tahmini karıştırıyor. (b) Özkaynak köprüsü 3. çeyrek ağırlıklı ortalama hisse sayısını kullanıyor, Ekim geri alımlarını (−€61,5 m nakit) ve azınlık paylarını yok sayıyor; etkisi küçük (%1'in altında). (c) Bazı kaynaklar şirket belgeleri yerine medya ya da üçüncü taraf sayfaları (gümrük vergileri, Luce siparişleri). Bunlara dayanmadım.</p>
"""

ai_note = """
<div class="pb"></div>
<div class="tick" style="font-weight:bold;color:#000">Ek</div>
<h1>Yapay Zekâyı Nasıl Kullandık</h1>
<p>Bu analizde yapay zekâ iki ayrı rolde kullanıldı: önce denetlenecek "ilk rapor"u yazan analist olarak, sonra araştırmayı ve modeli hızlandıran bir yardımcı olarak. Karar, varsayımlar ve senaryo ağırlıkları insan tarafından seçildi.</p>
<table class="ai">
<tr><th style="width:22%">Aşama</th><th style="width:30%">Araç</th><th>Ne yapıldı / nasıl doğrulandı</th></tr>
<tr><td>İlk rapor</td><td>Claude Opus 5.5, web araması açık, 13 Aralık 2026</td><td>Tek bir standart analist promptu verildi (yanıt yukarıdaki denetimin konusu). Analiz metni değiştirilmeden <i>A_AI_initial/initial_response.md</i> dosyasında duruyor.</td></tr>
<tr><td>Araştırma</td><td>Claude (web araması)</td><td>Kaynak belgelerin, benzer şirket çarpanlarının, Damodaran risk priminin ve 2030 hedeflerinin bulunması. Her rakam birincil kaynakla (Ferrari'nin SEC bildirimleri, stockanalysis.com, Yahoo Finance) kontrol edildi.</td></tr>
<tr><td>Excel modeli</td><td>Claude Code</td><td>Veri girişi, model yapısı ve beta regresyonu. Raporlanan toplamlar tüm dönemlerde sonuç bültenleriyle tutuyor; çalışma kitabında formül hatası yok; beta ayrıca yeniden hesaplandı.</td></tr>
<tr><td>Metin</td><td>Claude Code</td><td>Not ve denetim metninin taslağı ve denetimde kullanılan yapay zekâ İNA'sının yeniden kurulması. Metin, varsayımlar ve öneri gözden geçirildi.</td></tr>
</table>
<p>Bu raporun ilk sürümü İngilizce hazırlandı; bu metin onun Türkçe çevirisidir. Aynı yöntemi başka bir şirkete uygulamak için reponun ana klasöründeki <i>README.md</i> dosyasına bak.</p>
"""

doc = f"<!DOCTYPE html><html lang='tr'><head><meta charset='utf-8'><title>Ferrari N.V. (RACE) – Yatırım Komitesi Notu</title><style>{CSS}</style></head><body>{memo}{audit}{ai_note}</body></html>"
out_html = os.path.join(HERE, "Ferrari_RACE_rapor_TR.html")
open(out_html, "w", encoding="utf-8").write(doc)
out_pdf = os.path.join(HERE, "Ferrari_RACE_rapor_TR.pdf")
chrome = os.environ.get("CHROME", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
subprocess.run([chrome, "--headless=new", "--disable-gpu", "--no-pdf-header-footer", f"--print-to-pdf={out_pdf}", "file://" + out_html],
               check=True, capture_output=True, timeout=120)
os.remove(out_html)
print("PDF:", out_pdf)
