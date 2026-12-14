"""Peers sheet: trading-multiple cross-check (called from build_model.py)."""


def build(wb, G):
    put, header, widths = G["put"], G["header"], G["widths"]
    BLUE, BLACK, GREEN, ITAL, YEL = G["BLUE"], G["BLACK"], G["GREEN"], G["ITAL"], G["YEL"]
    NUM, NUM1, EUR2, PCT, MULT = G["NUM"], G["NUM1"], G["EUR2"], G["PCT"], G["MULT"]
    M_ = G["M_"]
    hrow = G["hrow"]
    ps = wb.create_sheet("Peers")
    put(ps, "A1", "Cross-check: trading multiples of listed luxury peers", font=G["TITLE"])
    put(ps, "A2", "Source: stockanalysis.com /statistics, /history and /forecast pages (S&P Global consensus), accessed 13 Dec 2026; multiples quoted at 11 Dec 2026 close and rescaled here to 20 Nov 2026 prices (net debt held constant). Local currency (AML in GBP).", font=ITAL)
    cols = ["Company", "Ticker", "Close 20 Nov 26", "Close 11 Dec 26", "Mkt cap 11 Dec (bn)", "EV 11 Dec (bn)", "Trailing P/E 11 Dec", "EV/EBIT TTM 11 Dec", "Consensus EPS FY2027E",
            "Mkt cap 20 Nov (bn)", "EV 20 Nov (bn)", "Trailing P/E 20 Nov", "EV/EBIT TTM 20 Nov", "P/E FY2027E 20 Nov", "Include in luxury set?"]
    header(ps, 4, cols)
    peers = [
        ("Hermès", "RMS.PA", 1225.50, 1230.00, 128.83, 118.80, 28.60, 17.49, 47.10, 1),
        ("Brunello Cucinelli", "BC.MI", 86.14, 82.90, 5.64, 6.70, 40.88, 26.74, 2.66, 1),
        ("Moncler", "MONC.MI", 39.49, 37.50, 10.20, 10.29, 15.97, 11.11, 2.48, 1),
        ("LVMH", "MC.PA", 381.95, 388.00, 191.32, 217.86, 17.69, 12.48, 23.32, 1),
        ("Porsche AG", "P911.DE", 43.49, 44.90, 40.90, 44.41, 18.71, 14.97, 1.66, 0),
    ]
    r0 = 5
    for i, p in enumerate(peers):
        r = r0 + i
        put(ps, f"A{r}", p[0])
        put(ps, f"B{r}", p[1])
        for j, v in enumerate(p[2:9]):
            put(ps, f"{'CDEFGHI'[j]}{r}", v, BLUE, '#,##0.00')
        put(ps, f"J{r}", f"=E{r}*C{r}/D{r}", BLACK, '#,##0.00')
        put(ps, f"K{r}", f"=F{r}-E{r}+J{r}", BLACK, '#,##0.00')
        put(ps, f"L{r}", f"=G{r}*C{r}/D{r}", BLACK, MULT)
        put(ps, f"M{r}", f"=K{r}/(F{r}/H{r})", BLACK, MULT)
        put(ps, f"N{r}", f"=C{r}/I{r}", BLACK, MULT)
        put(ps, f"O{r}", p[9], BLUE, '0')
    rl = r0 + len(peers) - 1
    r = rl + 1
    put(ps, f"A{r}", "Median – luxury set (excl. Porsche)", bold=True)
    for c in "LMN":
        put(ps, f"{c}{r}", f"=MEDIAN({c}{r0}:{c}{rl-1})", BLACK, MULT, bold=True)
    med = r
    r += 1
    put(ps, f"A{r}", "Hermès (closest brand / scarcity analogue)", bold=True)
    for c in "LMN":
        put(ps, f"{c}{r}", f"={c}{r0}", BLACK, MULT)
    her = r
    r += 1
    put(ps, f"A{r}", "Ferrari at €363.10", bold=True)
    put(ps, f"L{r}", f"={M_('price')}/((Historical!$E${hrow['np']}+Historical!$G${hrow['np']}-Historical!$F${hrow['np']})/{M_('dil_shares')})", BLACK, MULT)
    put(ps, f"M{r}", f"={M_('ev')}/(Historical!$E${hrow['ebit']}+Historical!$G${hrow['ebit']}-Historical!$F${hrow['ebit']})", BLACK, MULT)
    put(ps, f"N{r}", f"={M_('price')}/$C${r+3}", BLACK, MULT)
    fer = r
    r += 2
    put(ps, f"A{r}", "Ferrari inputs", bold=True)
    r += 1
    put(ps, f"A{r}", "Consensus EPS FY2027E (€) – stockanalysis.com/quote/bit/RACE/forecast (8 Dec 2026, 18 analysts)")
    put(ps, f"C{r}", 11.12, BLUE, '0.00')
    eps27 = r
    r += 1
    put(ps, f"A{r}", "TTM EBIT to Sep 2026 (€m) = FY2025 + 9M26 − 9M25")
    put(ps, f"C{r}", f"=Historical!$E${hrow['ebit']}+Historical!$G${hrow['ebit']}-Historical!$F${hrow['ebit']}", GREEN, NUM)
    ttm_ebit = r
    r += 2
    header(ps, r, ["Implied Ferrari value per share (€)", "", "Peer median", "Hermès"])
    r += 1
    put(ps, f"A{r}", "P/E FY2027E × consensus EPS 2027E")
    put(ps, f"C{r}", f"=N{med}*$C${eps27}", BLACK, EUR2)
    put(ps, f"D{r}", f"=N{her}*$C${eps27}", BLACK, EUR2)
    r += 1
    put(ps, f"A{r}", "EV/EBIT TTM × Ferrari TTM EBIT → equity per share")
    put(ps, f"C{r}", f"=(M{med}*$C${ttm_ebit}+{M_('netcash_adj')}-{M_('nci')})/{M_('dil_shares')}", BLACK, EUR2)
    put(ps, f"D{r}", f"=(M{her}*$C${ttm_ebit}+{M_('netcash_adj')}-{M_('nci')})/{M_('dil_shares')}", BLACK, EUR2)
    r += 1
    put(ps, f"A{r}", "Market price (€)")
    put(ps, f"C{r}", f"={M_('price')}", GREEN, EUR2)
    r += 2
    notes = [
        "Reading: Ferrari trades at a premium even to Hermès on forward P/E. Hermès has net cash of ~€12bn, 41% operating margin and lower capital intensity (no car platforms or F1 cost base), so it is a ceiling rather than a floor.",
        "Porsche AG is shown for contrast only (auto peer in a margin collapse – FY2025 RoS 1.1%), and excluded from the median. Aston Martin (loss-making) excluded entirely.",
        "Caveats: multiples are a December snapshot of consensus rather than 20 Nov; peer EV definitions follow the data vendor (leases may be treated differently); EV/EBIT used because no reliable free forward EV/EBITDA was available.",
    ]
    for t in notes:
        put(ps, f"A{r}", t, font=ITAL)
        r += 1
    widths(ps, {"A": 34, "B": 10, **{c: 12 for c in "CDEFGHIJKLMNO"}})
    G["peer_rows"] = dict(med=med, her=her, fer=fer)
