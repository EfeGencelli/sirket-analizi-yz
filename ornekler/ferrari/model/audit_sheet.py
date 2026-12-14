"""AI_Audit sheet: calculations behind the audit of the initial AI report (called from build_model.py)."""
import datetime as dt


def build(wb, G):
    put, header, widths = G["put"], G["header"], G["widths"]
    BLUE, BLACK, GREEN, ITAL, YEL, BOLD = G["BLUE"], G["BLACK"], G["GREEN"], G["ITAL"], G["YEL"], G["BOLD"]
    NUM, EUR2, PCT, PCT2, MULT, DATE = G["NUM"], G["EUR2"], G["PCT"], G["PCT2"], G["MULT"], G["DATE"]
    M_, hrow, wrow = G["M_"], G["hrow"], G["wrow"]
    L = G["L"]
    au = wb.create_sheet("AI_Audit")
    put(au, "A1", "AI audit – evidence and quantification for the corrections to the initial AI report", font=G["TITLE"])
    put(au, "A2", "Blue = figures quoted from the AI report (A_AI_initial/initial_response.md) or replica parameters taken from it; green = links to this model's evidence.", font=ITAL)

    # ---------------- Finding 1: cost of capital ----------------
    r = 4
    put(au, f"A{r}", "Finding 1 – Cost of equity built on unsupported beta and ERP (AI §7)", bold=True)
    r += 1
    header(au, r, ["Input", "AI report", "Evidence (this model)", "Difference"])
    rows = [("Risk-free rate", 0.033, f"=WACC!$B${wrow['rf']}", PCT2),
            ("Beta", 0.95, f"=WACC!$B${wrow['beta']}", '0.00'),
            ("Equity risk premium", 0.05, f"=WACC!$B${wrow['erp']}", PCT2)]
    f1 = {}
    for lab, ai, ev, fmt in rows:
        r += 1
        put(au, f"A{r}", lab)
        put(au, f"B{r}", ai, BLUE, fmt)
        put(au, f"C{r}", ev, GREEN, fmt)
        put(au, f"D{r}", f"=C{r}-B{r}", BLACK, fmt)
        f1[lab] = r
    r += 1
    put(au, f"A{r}", "Cost of equity (CAPM)", bold=True)
    put(au, f"B{r}", f"=B{f1['Risk-free rate']}+B{f1['Beta']}*B{f1['Equity risk premium']}", BLACK, PCT2, bold=True)
    put(au, f"C{r}", f"=C{f1['Risk-free rate']}+C{f1['Beta']}*C{f1['Equity risk premium']}", BLACK, PCT2, bold=True)
    put(au, f"D{r}", f"=C{r}-B{r}", BLACK, PCT2)
    ke_row = r
    r += 1
    put(au, f"A{r}", "Raw regression beta ± 2 standard errors (Beta sheet)")
    put(au, f"B{r}", "=Beta!$J$6-2*Beta!$J$9", GREEN, '0.00')
    put(au, f"C{r}", "=Beta!$J$6+2*Beta!$J$9", GREEN, '0.00')
    put(au, f"D{r}", "← 0.95 lies inside the band; the ERP of 5% has no source in the AI report and is ~0.8pp above Damodaran's implied ERP", font=ITAL)
    r += 2
    put(au, f"A{r}", "Replica of the AI's own base-case DCF (value-driver method, AI §8.1)", bold=True)
    r += 1
    params = [("2026E revenue (€m)", 7650, NUM), ("Revenue growth 2027", 0.07, PCT), ("Revenue growth 2036", 0.035, PCT),
              ("EBIT margin 2027", 0.302, PCT), ("EBIT margin 2036", 0.31, PCT), ("Tax rate", 0.23, PCT),
              ("RONIC explicit period", 0.35, PCT), ("RONIC terminal", 0.25, PCT), ("Terminal growth", 0.03, PCT),
              ("Net industrial cash (€m)", 219, NUM), ("Diluted shares (m)", 176.5, '0.0')]
    P = {}
    for lab, v, fmt in params:
        put(au, f"A{r}", lab)
        put(au, f"B{r}", v, BLUE, fmt)
        P[lab] = f"$B${r}"
        r += 1
    put(au, f"A{r}", "Valuation date")
    put(au, f"B{r}", f"=Assumptions!$B$4", GREEN, DATE)
    VD = f"$B${r}"
    r += 2
    header(au, r, ["Year", "Growth", "Revenue", "EBIT margin", "NOPAT", "FCFF = NOPAT×(1−g/RONIC)", "t (years)", "DF @ AI 8.05%", "PV @ AI", "DF @ evidence Ke", "PV @ evidence"])
    r += 1
    first = r
    for i, y in enumerate(range(2027, 2037)):
        put(au, f"A{r}", y, BLACK, '0')
        put(au, f"B{r}", f"={P['Revenue growth 2027']}+({P['Revenue growth 2036']}-{P['Revenue growth 2027']})*{i}/9", BLACK, PCT)
        prev = P["2026E revenue (€m)"] if i == 0 else f"C{r-1}"
        put(au, f"C{r}", f"={prev}*(1+B{r})", BLACK, NUM)
        put(au, f"D{r}", f"={P['EBIT margin 2027']}+({P['EBIT margin 2036']}-{P['EBIT margin 2027']})*{i}/9", BLACK, PCT)
        put(au, f"E{r}", f"=C{r}*D{r}*(1-{P['Tax rate']})", BLACK, NUM)
        put(au, f"F{r}", f"=E{r}*(1-B{r}/{P['RONIC explicit period']})", BLACK, NUM)
        put(au, f"G{r}", f"=(DATE({y},7,1)-{VD})/365", BLACK, '0.00')
        put(au, f"H{r}", f"=1/(1+$B${ke_row})^G{r}", BLACK, '0.0000')
        put(au, f"I{r}", f"=F{r}*H{r}", BLACK, NUM)
        put(au, f"J{r}", f"=1/(1+$C${ke_row})^G{r}", BLACK, '0.0000')
        put(au, f"K{r}", f"=F{r}*J{r}", BLACK, NUM)
        r += 1
    last = r - 1
    put(au, f"A{r}", "Terminal value (end-2036)", bold=True)
    put(au, f"F{r}", f"=E{last}*(1+{P['Terminal growth']})*(1-{P['Terminal growth']}/{P['RONIC terminal']})", BLACK, NUM)
    put(au, f"G{r}", f"=(DATE(2036,12,31)-{VD})/365", BLACK, '0.00')
    put(au, f"I{r}", f"=F{r}/($B${ke_row}-{P['Terminal growth']})/(1+$B${ke_row})^G{r}", BLACK, NUM)
    put(au, f"K{r}", f"=F{r}/($C${ke_row}-{P['Terminal growth']})/(1+$C${ke_row})^G{r}", BLACK, NUM)
    tv = r
    r += 1
    put(au, f"A{r}", "Value per share (€)", bold=True)
    put(au, f"I{r}", f"=(SUM(I{first}:I{tv})+{P['Net industrial cash (€m)']})/{P['Diluted shares (m)']}", BLACK, EUR2, bold=True)
    put(au, f"K{r}", f"=(SUM(K{first}:K{tv})+{P['Net industrial cash (€m)']})/{P['Diluted shares (m)']}", BLACK, EUR2, bold=True)
    vps = r
    r += 1
    put(au, f"A{r}", "AI's reported base value (€) / replica error")
    put(au, f"B{r}", 232, BLUE, EUR2)
    put(au, f"I{r}", f"=I{vps}/B{r}-1", BLACK, PCT)
    put(au, f"J{r}", "← replica within a few % of the AI's figure, so the method is reproduced", font=ITAL)
    r += 1
    put(au, f"A{r}", "Effect of evidence-based Ke on the AI's own value", bold=True)
    put(au, f"K{r}", f"=K{vps}/I{vps}-1", BLACK, PCT, bold=True)
    f1_effect = r
    r += 1
    put(au, f"A{r}", "Upside/(downside) vs €363.10: AI rate → evidence rate")
    put(au, f"I{r}", f"=I{vps}/{M_('price')}-1", BLACK, PCT)
    put(au, f"K{r}", f"=K{vps}/{M_('price')}-1", BLACK, PCT)
    r += 1
    put(au, f"A{r}", "Note: the AI pairs a high discount rate (8.05%) with a generous terminal growth of 3.0% (close to the 3.36% risk-free rate). Both choices are unsupported; they partly offset, which hides how sensitive the conclusion is.", font=ITAL)

    # ---------------- Finding 2: historical FCF ----------------
    r += 3
    put(au, f"A{r}", "Finding 2 – Mis-stated 2022 base year distorts the cash-flow trend (AI §3 table)", bold=True)
    r += 1
    header(au, r, ["Item (2022, €m)", "AI report", "Reported", "AI error", "Error %"])
    items = [("Industrial free cash flow", 920, f"=Historical!$B${hrow['ifcf']}"),
             ("EBITDA", 1769, f"=Historical!$B${hrow['ebitda']}"),
             ("Capital expenditures", 810, f"=Historical!$B${hrow['capex']}")]
    f2 = {}
    for lab, ai, rep in items:
        r += 1
        put(au, f"A{r}", lab)
        put(au, f"B{r}", ai, BLUE, NUM)
        put(au, f"C{r}", rep, GREEN, NUM)
        put(au, f"D{r}", f"=B{r}-C{r}", BLACK, NUM)
        put(au, f"E{r}", f"=B{r}/C{r}-1", BLACK, PCT)
        f2[lab] = r
    r += 2
    header(au, r, ["Derived metric", "Using AI 2022", "Using reported 2022", "Difference"])
    r += 1
    put(au, f"A{r}", "Industrial FCF CAGR 2022–2025")
    put(au, f"B{r}", f"=(Historical!$E${hrow['ifcf']}/B{f2['Industrial free cash flow']})^(1/3)-1", BLACK, PCT)
    put(au, f"C{r}", f"=(Historical!$E${hrow['ifcf']}/C{f2['Industrial free cash flow']})^(1/3)-1", BLACK, PCT)
    put(au, f"D{r}", f"=C{r}-B{r}", BLACK, PCT)
    r += 1
    put(au, f"A{r}", "Industrial FCF / net profit, 2022")
    put(au, f"B{r}", f"=B{f2['Industrial free cash flow']}/Historical!$B${hrow['np']}", BLACK, PCT)
    put(au, f"C{r}", f"=C{f2['Industrial free cash flow']}/Historical!$B${hrow['np']}", BLACK, PCT)
    put(au, f"D{r}", f"=C{r}-B{r}", BLACK, PCT)
    r += 1
    put(au, f"A{r}", "Average FCF conversion 2022–2025 (Σ IFCF / Σ net profit)")
    put(au, f"B{r}", f"=(B{f2['Industrial free cash flow']}+SUM(Historical!$C${hrow['ifcf']}:$E${hrow['ifcf']}))/SUM(Historical!$B${hrow['np']}:$E${hrow['np']})", BLACK, PCT)
    put(au, f"C{r}", f"=SUM(Historical!$B${hrow['ifcf']}:$E${hrow['ifcf']})/SUM(Historical!$B${hrow['np']}:$E${hrow['np']})", BLACK, PCT)
    put(au, f"D{r}", f"=C{r}-B{r}", BLACK, PCT)
    avgconv = r
    r += 1
    put(au, f"A{r}", "2025 conversion (single year used by the AI, 'flattered by F80 advances')")
    put(au, f"C{r}", f"=Historical!$E${hrow['ifcf']}/Historical!$E${hrow['np']}", BLACK, PCT)
    r += 1
    put(au, f"A{r}", "Normalised 2026E FCF at avg. 2022–25 conversion × 2026E EPS guidance × diluted shares (€m)")
    put(au, f"C{r}", f"=C{avgconv}*{M_('eps26')}*{M_('dil_shares')}", BLACK, NUM)
    put(au, f"D{r}", f"={M_('ifcf26')}", GREEN, NUM)
    put(au, f"E{r}", "← vs guidance 'up to' €1.65bn", font=ITAL)
    norm = r
    r += 1
    put(au, f"A{r}", "FCF yield on market cap: guidance vs normalised")
    put(au, f"C{r}", f"=C{norm}/{M_('mcap')}", BLACK, PCT2)
    put(au, f"D{r}", f"=D{norm}/{M_('mcap')}", BLACK, PCT2)
    r += 1
    put(au, f"A{r}", "Reading: the true 2022 base is lower, so cash conversion has improved more (and more recently) than the AI shows; the 2025–26 FCF level includes F80 advances and positive working capital that should not be capitalised.", font=ITAL)

    # ---------------- Finding 3: margin of safety / recommendation ----------------
    r += 3
    put(au, f"A{r}", "Finding 3 – Margin of safety and entry price contradict the AI's own valuation (AI §1, §10)", bold=True)
    r += 1
    header(au, r, ["Item", "Value", "Note"])
    vals = [("Price (€)", f"={M_('price')}", "Market_Data", EUR2, GREEN),
            ("AI probability-weighted value (€)", 230, "AI §8.1", EUR2, BLUE),
            ("AI bull value (€)", 294, "AI §8.1", EUR2, BLUE),
            ("AI suggested entry zone – midpoint (€)", 255, "AI §1/§10: 'accumulate below about €250–260'", EUR2, BLUE),
            ("AI's MoS figure 1: price / value − 1", "=B{p}/B{v}-1", "AI writes −58% (this is a premium, not a margin of safety)", PCT, BLACK),
            ("AI's MoS figure 2: value / price − 1", "=B{v}/B{p}-1", "AI writes 'about −37%' – correct definition (BMA: discount of price to value)", PCT, BLACK),
            ("Entry midpoint vs AI's own weighted value", "=B{e}/B{v}-1", "entry price is ABOVE the AI's own value → negative margin of safety at entry", PCT, BLACK),
            ("Entry price with a 15% MoS on AI value (€)", "=B{v}*(1-0.15)", "consistent rule: buy only at a discount to value", EUR2, BLACK),
            ("Entry price with a 15% MoS on this model's weighted value (€)", "=DCF!$E$10*(1-0.15)", "link to DCF summary", EUR2, BLACK),
            ("AI implied IRR at today's price (base)", 0.062, "AI §8.3", PCT, BLUE),
            ("AI cost of equity", f"=B{ke_row}", "AI §7", PCT, BLACK),
            ("Expected excess return (base IRR − Ke)", "=B{i}-B{k}", "negative in all three AI scenarios (5.1–7.2% vs 8%) → 'Avoid' for new money", PCT, BLACK)]
    idx = {}
    start = r + 1
    for n, (lab, v, note, fmt, font) in enumerate(vals):
        rr = start + n
        idx[n] = rr
    keys = dict(p=idx[0], v=idx[1], e=idx[3], i=idx[9], k=idx[10])
    for n, (lab, v, note, fmt, font) in enumerate(vals):
        rr = idx[n]
        if isinstance(v, str):
            v = v.format(**keys)
        put(au, f"A{rr}", lab)
        put(au, f"B{rr}", v, font, fmt)
        put(au, f"C{rr}", note, font=ITAL)
    widths(au, {"A": 62, "B": 14, "C": 16, "D": 14, "E": 14, "F": 18, "G": 10, "H": 12, "I": 12, "J": 14, "K": 14})
