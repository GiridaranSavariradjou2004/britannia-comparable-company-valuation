from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter

FONT = "Arial"
BLUE = "0000FF"
GREEN = "008000"
BLACK = "000000"
NAVY = "1F3864"
YELLOW = PatternFill("solid", fgColor="FFFF00")
HDR = PatternFill("solid", fgColor="1F3864")
SUB = PatternFill("solid", fgColor="D9E1F2")
TGT = PatternFill("solid", fgColor="FFF2CC")
GREY = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(top=thin, bottom=thin, left=thin, right=thin)

F_INR = '#,##0;(#,##0);"-"'
F_INR1 = '#,##0.0;(#,##0.0);"-"'
F_PX = '#,##0.00'
F_X = '0.0"x"'
F_PCT = '0.0%;(0.0%);"-"'
F_PCT0 = '0%'

wb = Workbook()


def font(color=BLACK, bold=False, size=10, italic=False):
    return Font(name=FONT, color=color, bold=bold, size=size, italic=italic)


def put(ws, ref, value, color=BLACK, fmt=None, bold=False, fill=None, align=None, wrap=False, italic=False, size=10, border=True):
    c = ws[ref]
    c.value = value
    c.font = font(color, bold, size, italic)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align or wrap:
        c.alignment = Alignment(horizontal=align, vertical="center" if not wrap else "top", wrap_text=wrap)
    if border:
        c.border = BORDER
    return c


def header(ws, row, labels, start_col=1, height=32):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=lab)
        c.font = Font(name=FONT, color="FFFFFF", bold=True, size=10)
        c.fill = HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = height


def title(ws, text, sub=None):
    ws["A1"].value = text
    ws["A1"].font = Font(name=FONT, size=14, bold=True, color=NAVY)
    if sub:
        ws["A2"].value = sub
        ws["A2"].font = Font(name=FONT, size=9, italic=True, color="595959")
    ws.sheet_view.showGridLines = False


def widths(ws, ws_widths):
    for k, v in ws_widths.items():
        ws.column_dimensions[k].width = v


def note(cell, text):
    cell.comment = Comment(text, "Analyst")
    cell.comment.width = 320
    cell.comment.height = 110


COMPANIES = [
    ("Britannia Industries", "BRITANNIA"),
    ("Nestle India", "NESTLEIND"),
    ("Tata Consumer Products", "TATACONSUM"),
    ("Marico", "MARICO"),
    ("Dabur India", "DABUR"),
    ("Bikaji Foods International", "BIKAJI"),
    ("Mrs Bectors Food Specialities", "BECTORFOOD"),
]
ROWS = [6, 8, 9, 10, 11, 12, 13]  # target row 6, peers 8..13

# ----------------------------------------------------------------------------------
# Sheet: Market Data
# ----------------------------------------------------------------------------------
md = wb.active
md.title = "Market Data"
title(md, "Market Data & Enterprise Value",
      "₹ Crore unless stated. Blue = hardcoded input from public sources; black = formula. Prices as of 8–11 Dec 2026 where available (see column C and 'Sources & Notes').")
header(md, 5, ["Company", "NSE ticker", "Price date / basis", "Share price (₹)", "Shares out. (Cr)",
               "Market cap (₹ Cr)", "Total debt (₹ Cr)", "Cash & equiv. (₹ Cr)", "Net debt / (net cash) (₹ Cr)",
               "Enterprise value (₹ Cr)", "Balance-sheet basis"], height=45)
md_data = [
    ("11-Dec-2026", 4907.40, 24.09, 1346.16, 90.82, "Mar-26 (Finology); excludes any liquid investments"),
    ("11-Dec-2026", 1279.20, 192.83, 24.44, 1340.87, "Latest per Finology"),
    ("c. Dec-2026 (Screener; verify)", 1146.00, 98.95, 2576.00, 2292.00, "FY26 (StockAnalysis)"),
    ("10-Dec-2026", 932.15, 129.43, 554.00, 2152.00, "Latest mrq (StockAnalysis)"),
    ("11-Dec-2026", 401.25, 177.41, 950.00, 2656.00, "Latest mrq (StockAnalysis)"),
    ("11-Dec-2026", 497.40, 25.07, 188.36, 247.68, "Latest per Finology"),
    ("c. Dec-2026 (Screener; verify)", 239.00, 30.74, 139.00, 264.00, "Sep-26 consolidated (Sovrenn)"),
]
for (name, tick), r, d in zip(COMPANIES, ROWS, md_data):
    fill = TGT if r == 6 else None
    put(md, f"A{r}", name, bold=(r == 6), fill=fill)
    put(md, f"B{r}", tick, fill=fill)
    put(md, f"C{r}", d[0], color=BLUE, fill=fill)
    put(md, f"D{r}", d[1], color=BLUE, fmt=F_PX, fill=fill)
    put(md, f"E{r}", d[2], color=BLUE, fmt='#,##0.00', fill=fill)
    put(md, f"F{r}", f"=D{r}*E{r}", fmt=F_INR, fill=fill)
    put(md, f"G{r}", d[3], color=BLUE, fmt=F_INR1, fill=fill)
    put(md, f"H{r}", d[4], color=BLUE, fmt=F_INR1, fill=fill)
    put(md, f"I{r}", f"=G{r}-H{r}", fmt=F_INR1, fill=fill)
    put(md, f"J{r}", f"=F{r}+I{r}", fmt=F_INR, fill=fill)
    put(md, f"K{r}", d[5], fill=fill)
put(md, "A7", "Peer set", bold=True, fill=SUB)
for col in "BCDEFGHIJK":
    put(md, f"{col}7", None, fill=SUB)
put(md, "A15", "Enterprise value = market cap + total debt − cash & equivalents. No minority-interest / preference-share / lease adjustment is made (data not available on a consistent basis).",
    border=False, italic=True, size=9)
put(md, "A16", "Shares outstanding for Britannia (24.09 Cr) is derived from reported Q2 FY27 profit ÷ EPS (₹720.97 Cr ÷ ₹29.93).", border=False, italic=True, size=9)
widths(md, {"A": 32, "B": 13, "C": 28, "D": 13, "E": 13, "F": 15, "G": 14, "H": 14, "I": 16, "J": 16, "K": 44})
md.freeze_panes = "B6"

# ----------------------------------------------------------------------------------
# Sheet: Financials
# ----------------------------------------------------------------------------------
fin = wb.create_sheet("Financials")
title(fin, "Financial Data — Trailing Twelve Months (TTM to Sep-2026 quarter, latest reported)",
      "₹ Crore unless stated. All multiples in this model are TRAILING; no forward multiples are mixed in. EBITDA / EBIT exclude other income. Yellow cells = analyst estimates.")
header(fin, 5, ["Company", "Basis", "Revenue (TTM)", "EBITDA (TTM)", "EBIT (TTM)", "Net profit (TTM, attrib.)",
                "Book equity", "Revenue growth (latest qtr YoY)", "Net profit growth (latest qtr YoY)", "Notes"], height=48)
basis = ["TTM Sep-26", "TTM Sep-26", "TTM Sep-26 (rolled fwd)", "TTM Sep-26", "TTM Sep-26", "TTM Sep-26", "TTM Sep-26 (derived)"]
for (name, _), r, b in zip(COMPANIES, ROWS, basis):
    fill = TGT if r == 6 else None
    put(fin, f"A{r}", name, bold=(r == 6), fill=fill)
    put(fin, f"B{r}", b, fill=fill)
put(fin, "A7", "Peer set", bold=True, fill=SUB)
for col in "BCDEFGHIJ":
    put(fin, f"{col}7", None, fill=SUB)

# Britannia
put(fin, "C6", "=4969.82+4718.92+4999.97+5597.79", color=BLUE, fmt=F_INR, fill=TGT)
note(fin["C6"], "Sum of reported consolidated revenue from operations: Q3 FY26 4,969.82; Q4 FY26 4,718.92; Q1 FY27 4,999.97; Q2 FY27 5,597.79 (NSE filings via MyAlgoMate).")
put(fin, "D6", "=980+853+840+1021", color=BLUE, fmt=F_INR, fill=TGT)
note(fin["D6"], "Consolidated EBITDA excl. other income: Q3 FY26 ~980 (adjusted); Q4 FY26 853; Q1 FY27 840; Q2 FY27 1,021 (company results coverage).")
put(fin, "E6", "=D6-$B$18", fmt=F_INR, fill=TGT)
put(fin, "F6", "=679.96+678.34+591.35+720.97", color=BLUE, fmt=F_INR, fill=TGT)
note(fin["F6"], "Net profit attributable to owners: Q3 FY26 679.96; Q4 FY26 678.34; Q1 FY27 591.35; Q2 FY27 720.97.")
put(fin, "G6", "=155.41*'Market Data'!E6", color=BLUE, fmt=F_INR, fill=TGT)
note(fin["G6"], "Book value per share ₹155.41 (Finology/Screener ~₹155) × shares outstanding.")
put(fin, "H6", 0.156, color=BLUE, fmt=F_PCT, fill=TGT)
put(fin, "I6", 0.102, color=BLUE, fmt=F_PCT, fill=TGT)
put(fin, "J6", "Q2 FY27 EBITDA margin 18.2% vs 19.7% a year ago; stock ~17% lower YTD.", fill=TGT)

# Nestle
put(fin, "C8", 25581, color=BLUE, fmt=F_INR)
put(fin, "D8", "=($B$19+'Market Data'!G8-'Market Data'!H8)/$B$20", fmt=F_INR)
put(fin, "E8", "=D8*$B$22", fmt=F_INR)
put(fin, "F8", "=$B$19/$B$21", fmt=F_INR)
put(fin, "G8", "=29.96*'Market Data'!E8", color=BLUE, fmt=F_INR)
put(fin, "H8", 0.064, color=BLUE, fmt=F_PCT)
put(fin, "I8", 0.053, color=BLUE, fmt=F_PCT)
put(fin, "J8", "EBITDA backed out of ValueResearch TTM EV/EBITDA (41.2x); net profit from TTM P/E (63.1x).")
# Tata Consumer
put(fin, "C9", "=$B$23+$B$27-$B$27/(1+$B$30)", fmt=F_INR)
put(fin, "D9", "=$B$24+$B$28-$B$28/(1+$B$31)", fmt=F_INR)
put(fin, "E9", "=$B$25+(D9-$B$24)", fmt=F_INR)
put(fin, "F9", "=$B$26+$B$29-$B$29/(1+$B$32)", fmt=F_INR)
put(fin, "G9", "=202.13*'Market Data'!E9", color=BLUE, fmt=F_INR)
put(fin, "H9", 0.14, color=BLUE, fmt=F_PCT)
put(fin, "I9", 0.157, color=BLUE, fmt=F_PCT)
put(fin, "J9", "FY26 + H1 FY27 − H1 FY26 roll-forward (inputs below). EBIT assumes D&A flat vs FY26.")
# Marico
put(fin, "C10", 14724, color=BLUE, fmt=F_INR)
put(fin, "D10", "=C10*$B$33", fmt=F_INR)
put(fin, "E10", "=C10*$B$34", fmt=F_INR)
put(fin, "F10", "=15.52*'Market Data'!E10", color=BLUE, fmt=F_INR)
put(fin, "G10", "=36.42*'Market Data'!E10", color=BLUE, fmt=F_INR)
put(fin, "H10", "=3950/3482-1", color=BLUE, fmt=F_PCT)
put(fin, "I10", "n.a.", align="right")
put(fin, "J10", "Margins from TTM Jun-26 (roic.ai) applied to TTM Sep-26 revenue; Q2 profit growth not found.")
# Dabur
put(fin, "C11", 13924, color=BLUE, fmt=F_INR)
put(fin, "D11", "=C11*$B$35", fmt=F_INR)
put(fin, "E11", "=C11*$B$36", fmt=F_INR)
put(fin, "F11", "=11.5*'Market Data'!E11", color=BLUE, fmt=F_INR)
put(fin, "G11", "=64.8*'Market Data'!E11", color=BLUE, fmt=F_INR)
put(fin, "H11", 0.116, color=BLUE, fmt=F_PCT)
put(fin, "I11", 0.117, color=BLUE, fmt=F_PCT)
put(fin, "J11", "Q2 FY27 EBITDA margin 18.1%; CEO transition announced with Q2 results.")
# Bikaji
put(fin, "C12", 3184, color=BLUE, fmt=F_INR)
put(fin, "D12", "=C12*$B$37", fmt=F_INR)
put(fin, "E12", "=D12-$B$38", fmt=F_INR)
put(fin, "F12", "=10.5*'Market Data'!E12", color=BLUE, fmt=F_INR)
put(fin, "G12", "=70.91*'Market Data'!E12", color=BLUE, fmt=F_INR)
put(fin, "H12", 0.13, color=BLUE, fmt=F_PCT)
put(fin, "I12", -0.112, color=BLUE, fmt=F_PCT)
put(fin, "J12", "Small cap; Q2 FY27 EBITDA margin fell to 12.6% from 15.4%.")
# Mrs Bectors
put(fin, "C13", "=$B$39+$B$40-$B$41", fmt=F_INR)
put(fin, "D13", "=C13*$B$42", fmt=F_INR)
put(fin, "E13", "=D13-$B$43", fmt=F_INR)
put(fin, "F13", "='Market Data'!F13/$B$44", fmt=F_INR)
put(fin, "G13", "=43.4*'Market Data'!E13", color=BLUE, fmt=F_INR)
put(fin, "H13", 0.143, color=BLUE, fmt=F_PCT)
put(fin, "I13", 0.253, color=BLUE, fmt=F_PCT)
put(fin, "J13", "Biscuit/bakery; contract manufacturing for Walmart; small cap.")

# Assumption block
put(fin, "A17", "Derivation inputs & estimates (blue = sourced input; yellow = analyst estimate)", bold=True, fill=SUB, border=False)
assump = [
    (18, "Britannia – TTM D&A estimate (₹ Cr)", 360, F_INR, True, "ESTIMATE: ~₹90 Cr/qtr, inferred from Q2 FY27 EBITDA→PBT bridge less est. finance cost. Used only to get EBIT."),
    (19, "Nestle – market cap used by ValueResearch (₹ Cr)", 257305, F_INR, False, "ValueResearch, 8-Dec-2026"),
    (20, "Nestle – TTM EV/EBITDA (x)", 41.2, F_X, False, "ValueResearch, 8-Dec-2026 (EBITDA may include small other income)"),
    (21, "Nestle – TTM P/E (x)", 63.1, F_X, False, "ValueResearch, 8-Dec-2026"),
    (22, "Nestle – EBIT / EBITDA conversion", "=41.84/45.38", '0.000', False, "From StockAnalysis TTM EBIT 41.84B ÷ EBITDA 45.38B (earlier TTM); D&A is small & stable"),
    (23, "Tata Consumer – FY26 revenue (₹ Cr)", 19390, F_INR, False, "StockAnalysis statistics (EV/Sales 5.88 on EV ₹1.14T) – derived"),
    (24, "Tata Consumer – FY26 EBITDA (₹ Cr)", 2645, F_INR, False, "StockAnalysis statistics"),
    (25, "Tata Consumer – FY26 EBIT (₹ Cr)", 1991, F_INR, False, "StockAnalysis statistics"),
    (26, "Tata Consumer – FY26 net income (₹ Cr)", 1468, F_INR, False, "StockAnalysis statistics"),
    (27, "Tata Consumer – H1 FY27 revenue (₹ Cr)", 11010, F_INR, False, "Company Q2 FY27 release (26-Oct-2026)"),
    (28, "Tata Consumer – H1 FY27 EBITDA (₹ Cr)", 1523, F_INR, False, "Company Q2 FY27 release"),
    (29, "Tata Consumer – H1 FY27 net profit (₹ Cr)", 897, F_INR, False, "Company Q2 FY27 release"),
    (30, "Tata Consumer – H1 revenue growth YoY", 0.13, F_PCT, False, "Company Q2 FY27 release"),
    (31, "Tata Consumer – H1 EBITDA growth YoY", 0.18, F_PCT, False, "Company Q2 FY27 release"),
    (32, "Tata Consumer – H1 net profit growth YoY", 0.22, F_PCT, False, "Company Q2 FY27 release"),
    (33, "Marico – TTM EBITDA margin", "=24.92/143.09", F_PCT, False, "roic.ai TTM to Jun-2026: EBITDA ₹24.92B on revenue ₹143.09B"),
    (34, "Marico – TTM EBIT margin", "=22.79/143.09", F_PCT, False, "roic.ai TTM to Jun-2026: EBIT ₹22.79B"),
    (35, "Dabur – EBITDA margin (ex other income)", 0.182, F_PCT, True, "ESTIMATE: FY-TTM 18.3% (StockAnalysis); Q2 FY27 reported 18.1%"),
    (36, "Dabur – EBIT margin", 0.151, F_PCT, True, "ESTIMATE: ValueResearch TTM EBIT margin 15.12%"),
    (37, "Bikaji – EBITDA margin", 0.13, F_PCT, True, "ESTIMATE: H1 FY27 reported 13.0% (EBITDA ₹217.7 Cr on ₹1,672.8 Cr)"),
    (38, "Bikaji – TTM D&A estimate (₹ Cr)", 108, F_INR, True, "ESTIMATE: ~₹26–28 Cr per quarter (Sovrenn quarterly table)"),
    (39, "Mrs Bectors – TTM revenue to Jun-26 (₹ Cr)", 2119, F_INR, False, "ValueResearch peer table (Sep-2026)"),
    (40, "Mrs Bectors – Q2 FY27 revenue (₹ Cr)", 630.5, F_INR1, False, "Company Q2 FY27 results"),
    (41, "Mrs Bectors – Q2 FY26 revenue (₹ Cr)", 551.4, F_INR1, False, "Company Q2 FY27 results (prior-year comparative)"),
    (42, "Mrs Bectors – EBITDA margin", 0.131, F_PCT, True, "ESTIMATE: Q2 FY27 reported 13.1%"),
    (43, "Mrs Bectors – TTM D&A estimate (₹ Cr)", 61, F_INR, True, "ESTIMATE: ~2.8% of revenue"),
    (44, "Mrs Bectors – TTM P/E (x)", 46.5, F_X, False, "Screener snapshot (price ₹239)"),
]
for r, lab, val, fmt, est, src in assump:
    put(fin, f"A{r}", lab)
    c = put(fin, f"B{r}", val, color=BLUE, fmt=fmt, fill=YELLOW if est else None)
    put(fin, f"C{r}", src, border=False, size=9, italic=True)
for r, fmt in [(6, None)]:
    pass
widths(fin, {"A": 44, "B": 24, "C": 15, "D": 15, "E": 15, "F": 16, "G": 14, "H": 16, "I": 17, "J": 70})
fin.freeze_panes = "B6"

# ----------------------------------------------------------------------------------
# Sheet: Peer Selection
# ----------------------------------------------------------------------------------
ps = wb.create_sheet("Peer Selection")
title(ps, "Peer Selection — Britannia Industries (India biscuits & bakery leader)",
      "Scores 1 (poor) – 5 (very close) are analyst judgement relative to Britannia. Weighted score drives the include/exclude decision.")
put(ps, "A3", "Inclusion threshold (weighted score ≥)", bold=True)
put(ps, "B3", 3.0, color=BLUE, fmt="0.0", fill=YELLOW)
put(ps, "A5", "Criterion weight →", bold=True, fill=SUB)
for col in "BC":
    put(ps, f"{col}5", None, fill=SUB)
weights = [0.25, 0.20, 0.10, 0.15, 0.15, 0.15]
for col, w in zip("DEFGHI", weights):
    put(ps, f"{col}5", w, color=BLUE, fmt=F_PCT0, fill=YELLOW, align="center")
put(ps, "J5", "=SUM(D5:I5)", fmt=F_PCT0, align="center")
put(ps, "K5", None, fill=SUB)
put(ps, "L5", "Weights must total 100%", border=False, italic=True, size=9)
header(ps, 6, ["Candidate", "NSE ticker", "Core business", "Industry", "Business model", "Geography", "Size",
               "Growth profile", "Profitability", "Weighted score", "Decision", "Rationale"], height=34)
cands = [
    ("Nestle India", "NESTLEIND", "Noodles, chocolates, dairy, nutrition, coffee", 5, 4, 5, 4, 3, 4,
     "Closest scale/quality benchmark: mass-market branded packaged food, pan-India distribution; slower growth, higher margin than Britannia."),
    ("Tata Consumer Products", "TATACONSUM", "Tea, salt, pulses/staples, coffee, RTD, Starbucks JV", 4, 4, 4, 5, 5, 3,
     "Similar market cap and double-digit growth; branded foods & beverages with large India distribution; lower margin."),
    ("Marico", "MARICO", "Hair oils, edible oils (Saffola), foods, personal care", 2, 3, 4, 5, 4, 4,
     "Similar-size Indian staples brand owner with strong pricing power; mostly personal care, so category overlap is partial."),
    ("Dabur India", "DABUR", "Ayurvedic/health care, juices, oral care, foods", 2, 3, 4, 3, 4, 4,
     "Large Indian branded-FMCG comparable; foods only a minority of sales. Borderline relevance but passes the screen."),
    ("Bikaji Foods International", "BIKAJI", "Ethnic snacks, namkeen, sweets, western snacks", 5, 4, 4, 1, 5, 2,
     "Direct packaged-snack peer growing double-digit; much smaller and lower-margin, so treated with caution."),
    ("Mrs Bectors Food Specialities", "BECTORFOOD", "Biscuits (Cremica), bakery (English Oven), contract mfg", 5, 3, 4, 1, 5, 2,
     "Most direct biscuit/bakery competitor listed in India; small, partly B2B/export, lower margin & returns."),
    ("ITC Ltd", "ITC", "Cigarettes (majority of profit), FMCG-others, hotels, agri, paper", 2, 2, 5, 3, 3, 2,
     "EXCLUDED: tobacco drives earnings and valuation; biscuits (Sunfeast) are a small part. Recent tobacco-tax shock distorts multiples."),
    ("Hindustan Unilever", "HINDUNILVR", "Home & personal care, foods, refreshment", 2, 3, 5, 2, 3, 4,
     "EXCLUDED: home/personal-care dominated; ice-cream demerger makes trailing financials non-comparable; size 4x Britannia."),
    ("Patanjali Foods", "PATANJALI", "Edible oils, food & FMCG (ex-Ruchi Soya)", 3, 2, 5, 3, 4, 1,
     "EXCLUDED: commodity edible-oil-led, ~4–5% EBITDA margin; multiples not meaningful against Britannia's ~18% margin."),
]
for i, c in enumerate(cands):
    r = 7 + i
    put(ps, f"A{r}", c[0], bold=True)
    put(ps, f"B{r}", c[1])
    put(ps, f"C{r}", c[2], wrap=True)
    for col, s in zip("DEFGHI", c[3:9]):
        put(ps, f"{col}{r}", s, color=BLUE, align="center")
    put(ps, f"J{r}", f"=SUMPRODUCT($D$5:$I$5,D{r}:I{r})", fmt="0.00", align="center")
    put(ps, f"K{r}", f'=IF(J{r}>=$B$3,"Include","Exclude")', bold=True, align="center")
    put(ps, f"L{r}", c[9], wrap=True)
    ps.row_dimensions[r].height = 42
put(ps, "A17", "Not considered because unlisted: Parle Products, Mondelez India (Cadbury/Oreo), ITC-unrelated private biscuit makers. Global biscuit peers (Mondelez, General Mills, etc.) are excluded for geography/market-structure differences.",
    border=False, italic=True, size=9)
put(ps, "A18", "Scoring guide — Size: 5 = market cap within ±50% of Britannia (₹1.18 lakh Cr); 1 = <₹15,000 Cr. Growth: relative to Britannia's ~15% latest-quarter revenue growth. Profitability: relative to Britannia's ~18% EBITDA margin.",
    border=False, italic=True, size=9)
widths(ps, {"A": 30, "B": 14, "C": 38, "D": 10, "E": 11, "F": 11, "G": 8, "H": 10, "I": 12, "J": 11, "K": 11, "L": 85})
ps.freeze_panes = "B7"

# ----------------------------------------------------------------------------------
# Sheet: Multiples
# ----------------------------------------------------------------------------------
mu = wb.create_sheet("Multiples")
title(mu, "Trading Multiples — Trailing (TTM) basis",
      "Equity-value multiples use market cap; enterprise-value multiples use EV from 'Market Data'. Statistics exclude Britannia (the target).")
header(mu, 5, ["Company", "Share price (₹)", "Market cap (₹ Cr)", "EV (₹ Cr)", "P/E", "P/B", "P/Sales",
               "EV/EBITDA", "EV/EBIT", "EV/Sales"], height=34)
for (name, _), r in zip(COMPANIES, ROWS):
    fill = TGT if r == 6 else None
    put(mu, f"A{r}", name, bold=(r == 6), fill=fill)
    put(mu, f"B{r}", f"='Market Data'!D{r}", color=GREEN, fmt=F_PX, fill=fill)
    put(mu, f"C{r}", f"='Market Data'!F{r}", color=GREEN, fmt=F_INR, fill=fill)
    put(mu, f"D{r}", f"='Market Data'!J{r}", color=GREEN, fmt=F_INR, fill=fill)
    put(mu, f"E{r}", f"=C{r}/Financials!F{r}", fmt=F_X, fill=fill)
    put(mu, f"F{r}", f"=C{r}/Financials!G{r}", fmt=F_X, fill=fill)
    put(mu, f"G{r}", f"=C{r}/Financials!C{r}", fmt=F_X, fill=fill)
    put(mu, f"H{r}", f"=D{r}/Financials!D{r}", fmt=F_X, fill=fill)
    put(mu, f"I{r}", f"=D{r}/Financials!E{r}", fmt=F_X, fill=fill)
    put(mu, f"J{r}", f"=D{r}/Financials!C{r}", fmt=F_X, fill=fill)
put(mu, "A7", "Peer set", bold=True, fill=SUB)
for col in "BCDEFGHIJ":
    put(mu, f"{col}7", None, fill=SUB)
put(mu, "A15", "Peer statistics (excl. Britannia)", bold=True, fill=SUB)
for col in "BCDEFGHIJ":
    put(mu, f"{col}15", None, fill=SUB)
stats = [(16, "Median", "MEDIAN({r})"), (17, "Mean", "AVERAGE({r})"), (18, "Minimum", "MIN({r})"),
         (19, "Maximum", "MAX({r})"), (20, "25th percentile", "QUARTILE({r},1)"), (21, "75th percentile", "QUARTILE({r},3)")]
for r, lab, f in stats:
    put(mu, f"A{r}", lab, bold=True)
    for col in "EFGHIJ":
        put(mu, f"{col}{r}", "=" + f.format(r=f"{col}$8:{col}$13"), fmt=F_X)
put(mu, "A23", "Britannia premium / (discount) to peer median", bold=True, fill=TGT)
for col in "BCD":
    put(mu, f"{col}23", None, fill=TGT)
for col in "EFGHIJ":
    put(mu, f"{col}23", f"={col}6/{col}16-1", fmt=F_PCT, fill=TGT, bold=True)
put(mu, "A24", "Britannia premium / (discount) to peer mean", bold=True)
for col in "BCD":
    put(mu, f"{col}24", None)
for col in "EFGHIJ":
    put(mu, f"{col}24", f"={col}6/{col}17-1", fmt=F_PCT)
put(mu, "A26", "P/B is shown for completeness only: Britannia's book equity is small relative to profits (ROE > 50%) because of high payouts, so P/B is not a meaningful valuation anchor here.",
    border=False, italic=True, size=9)
put(mu, "A27", "EV/Sales ignores margin differences between companies (Nestle ~24% EBITDA margin vs Bikaji/Bectors ~13%); it is given low weight in the valuation.",
    border=False, italic=True, size=9)
widths(mu, {"A": 44, "B": 14, "C": 16, "D": 15, "E": 10, "F": 10, "G": 10, "H": 12, "I": 10, "J": 10})
mu.freeze_panes = "B6"

# ----------------------------------------------------------------------------------
# Sheet: Operating Comps
# ----------------------------------------------------------------------------------
oc = wb.create_sheet("Operating Comps")
title(oc, "Operating & Quality Comparison",
      "ROE = TTM net profit ÷ latest book equity. ROCE = TTM EBIT ÷ (book equity + total debt). Growth = latest reported quarter YoY.")
header(oc, 5, ["Company", "Revenue growth (qtr YoY)", "Net profit growth (qtr YoY)", "EBITDA margin", "EBIT margin",
               "Net margin", "ROE", "ROCE", "Net debt / EBITDA (x)", "Debt / equity (x)", "Market cap (₹ Cr)",
               "Peer similarity score (1–5)"], height=48)
ps_row = {8: 7, 9: 8, 10: 9, 11: 10, 12: 11, 13: 12}
for (name, _), r in zip(COMPANIES, ROWS):
    fill = TGT if r == 6 else None
    put(oc, f"A{r}", name, bold=(r == 6), fill=fill)
    put(oc, f"B{r}", f"=Financials!H{r}", color=GREEN, fmt=F_PCT, fill=fill, align="right")
    put(oc, f"C{r}", f"=Financials!I{r}", color=GREEN, fmt=F_PCT, fill=fill, align="right")
    put(oc, f"D{r}", f"=Financials!D{r}/Financials!C{r}", fmt=F_PCT, fill=fill)
    put(oc, f"E{r}", f"=Financials!E{r}/Financials!C{r}", fmt=F_PCT, fill=fill)
    put(oc, f"F{r}", f"=Financials!F{r}/Financials!C{r}", fmt=F_PCT, fill=fill)
    put(oc, f"G{r}", f"=Financials!F{r}/Financials!G{r}", fmt=F_PCT, fill=fill)
    put(oc, f"H{r}", f"=Financials!E{r}/(Financials!G{r}+'Market Data'!G{r})", fmt=F_PCT, fill=fill)
    put(oc, f"I{r}", f"='Market Data'!I{r}/Financials!D{r}", fmt='0.00"x";(0.00"x");"-"', fill=fill)
    put(oc, f"J{r}", f"='Market Data'!G{r}/Financials!G{r}", fmt='0.00"x";(0.00"x");"-"', fill=fill)
    put(oc, f"K{r}", f"='Market Data'!F{r}", color=GREEN, fmt=F_INR, fill=fill)
    if r == 6:
        put(oc, f"L{r}", "target", fill=fill, align="center")
    else:
        put(oc, f"L{r}", f"='Peer Selection'!J{ps_row[r]}", color=GREEN, fmt="0.00", fill=fill, align="center")
put(oc, "A7", "Peer set", bold=True, fill=SUB)
for col in "BCDEFGHIJKL":
    put(oc, f"{col}7", None, fill=SUB)
put(oc, "A15", "Peer statistics (excl. Britannia)", bold=True, fill=SUB)
for col in "BCDEFGHIJKL":
    put(oc, f"{col}15", None, fill=SUB)
fmt_map = {"B": F_PCT, "C": F_PCT, "D": F_PCT, "E": F_PCT, "F": F_PCT, "G": F_PCT, "H": F_PCT,
           "I": '0.00"x";(0.00"x");"-"', "J": '0.00"x";(0.00"x");"-"', "K": F_INR}
for r, lab, f in [(16, "Median", "MEDIAN({r})"), (17, "Mean", "AVERAGE({r})"), (18, "Minimum", "MIN({r})"), (19, "Maximum", "MAX({r})")]:
    put(oc, f"A{r}", lab, bold=True)
    for col in "BCDEFGHIJK":
        put(oc, f"{col}{r}", "=" + f.format(r=f"{col}$8:{col}$13"), fmt=fmt_map[col])
    put(oc, f"L{r}", None)
put(oc, "A21", "Britannia rank among 7 companies (1 = highest)", bold=True, fill=TGT)
for col in "BCDEFGH":
    put(oc, f"{col}21", f'=1+COUNTIF({col}$8:{col}$13,">"&{col}6)', fill=TGT, align="center", bold=True)
for col in "IJKL":
    put(oc, f"{col}21", None, fill=TGT)
put(oc, "A22", "Britannia vs peer median (percentage-point / % gap)", bold=True)
for col in "BCDEFGH":
    put(oc, f"{col}22", f"={col}6-{col}16", fmt='0.0%;(0.0%);"-"')
for col in "IJKL":
    put(oc, f"{col}22", None)

# Premium / discount rationale table
put(oc, "A25", "Why peers trade at premium / discount multiples (step 11)", bold=True, fill=SUB, border=False)
header(oc, 26, ["Company", "EV/EBITDA", "vs peer median", "P/E", "vs peer median", "Read-across"], height=30)
oc.merge_cells("F26:L26")
RATIONALE = {}
import json, os
if os.path.exists("data/rationale.json"):
    RATIONALE = json.load(open("data/rationale.json"))
for i, ((name, _), r) in enumerate(zip(COMPANIES[1:], ROWS[1:])):
    rr = 27 + i
    put(oc, f"A{rr}", name, bold=True)
    put(oc, f"B{rr}", f"=Multiples!H{r}", color=GREEN, fmt=F_X)
    put(oc, f"C{rr}", f'=IF(B{rr}>=Multiples!$H$16,"Premium ","Discount ")&TEXT(ABS(B{rr}/Multiples!$H$16-1),"0%")')
    put(oc, f"D{rr}", f"=Multiples!E{r}", color=GREEN, fmt=F_X)
    put(oc, f"E{rr}", f'=IF(D{rr}>=Multiples!$E$16,"Premium ","Discount ")&TEXT(ABS(D{rr}/Multiples!$E$16-1),"0%")')
    put(oc, f"F{rr}", RATIONALE.get(name, "tbd"), wrap=True)
    oc.merge_cells(f"F{rr}:L{rr}")
    oc.row_dimensions[rr].height = 56
rr = 33
put(oc, f"A{rr}", "Britannia (target)", bold=True, fill=TGT)
put(oc, f"B{rr}", "=Multiples!H6", color=GREEN, fmt=F_X, fill=TGT)
put(oc, f"C{rr}", f'=IF(B{rr}>=Multiples!$H$16,"Premium ","Discount ")&TEXT(ABS(B{rr}/Multiples!$H$16-1),"0%")', fill=TGT)
put(oc, f"D{rr}", "=Multiples!E6", color=GREEN, fmt=F_X, fill=TGT)
put(oc, f"E{rr}", f'=IF(D{rr}>=Multiples!$E$16,"Premium ","Discount ")&TEXT(ABS(D{rr}/Multiples!$E$16-1),"0%")', fill=TGT)
put(oc, f"F{rr}", RATIONALE.get("Britannia Industries", "tbd"), wrap=True, fill=TGT)
oc.merge_cells(f"F{rr}:L{rr}")
oc.row_dimensions[rr].height = 70
widths(oc, {"A": 44, "B": 14, "C": 15, "D": 13, "E": 14, "F": 11, "G": 10, "H": 10, "I": 13, "J": 12, "K": 14, "L": 14})
oc.freeze_panes = "B6"

# ----------------------------------------------------------------------------------
# Sheet: Valuation
# ----------------------------------------------------------------------------------
va = wb.create_sheet("Valuation")
title(va, "Implied Valuation — Britannia Industries",
      "Peer multiples (25th pct / median / 75th pct) applied to Britannia's TTM metrics. Weights and premium/(discount) are analyst inputs (yellow).")
put(va, "A4", "A. Britannia metrics (linked)", bold=True, fill=SUB)
put(va, "B4", None, fill=SUB)
links = [
    (5, "Current share price (₹)", "='Market Data'!D6", F_PX),
    (6, "Shares outstanding (Cr)", "='Market Data'!E6", '#,##0.00'),
    (7, "Net debt (₹ Cr)", "='Market Data'!I6", F_INR1),
    (8, "Revenue – TTM (₹ Cr)", "=Financials!C6", F_INR),
    (9, "EBITDA – TTM (₹ Cr)", "=Financials!D6", F_INR),
    (10, "EBIT – TTM (₹ Cr)", "=Financials!E6", F_INR),
    (11, "Net profit – TTM (₹ Cr)", "=Financials!F6", F_INR),
    (12, "Book equity (₹ Cr)", "=Financials!G6", F_INR),
]
for r, lab, f, fmt in links:
    put(va, f"A{r}", lab)
    put(va, f"B{r}", f, color=GREEN, fmt=fmt)
put(va, "A13", "EPS – TTM (₹)"); put(va, "B13", "=B11/B6", fmt=F_PX)
put(va, "A14", "Book value per share (₹)"); put(va, "B14", "=B12/B6", fmt=F_PX)
put(va, "A15", "Sales per share (₹)"); put(va, "B15", "=B8/B6", fmt=F_PX)
put(va, "A16", "Current market cap (₹ Cr)"); put(va, "B16", "='Market Data'!F6", color=GREEN, fmt=F_INR)

put(va, "A18", "B. Peer multiples applied to Britannia (per-share values in ₹)", bold=True, fill=SUB, border=False)
header(va, 19, ["Method", "Britannia metric", "Metric basis", "Peer 25th pct", "Peer median", "Peer 75th pct",
                "Weight", "Premium / (discount) applied", "Implied price @ 25th pct", "Implied price @ median",
                "Implied price @ 75th pct", "Upside @ median vs current", "Role"], height=48)
methods = [
    (20, "P/E", "$B$13", "EPS (₹)", "E", "eq", 0.30, "Secondary – after-tax earnings; widely used for Indian staples"),
    (21, "EV/EBITDA", "$B$9", "EBITDA (₹ Cr)", "H", "ev", 0.40, "Primary – capital-structure and D&A neutral; margins comparable"),
    (22, "EV/EBIT", "$B$10", "EBIT (₹ Cr)", "I", "ev", 0.20, "Supporting – captures D&A differences (EBIT partly estimated)"),
    (23, "EV/Sales", "$B$8", "Revenue (₹ Cr)", "J", "ev", 0.10, "Cross-check only – ignores margin differences"),
    (24, "P/Sales", "$B$15", "Sales per share (₹)", "G", "eq", 0.00, "Reference only (not weighted)"),
    (25, "P/B", "$B$14", "BVPS (₹)", "F", "eq", 0.00, "Not meaningful – ROE > 50%, tiny book equity"),
]
for r, name, metric, basis_txt, mcol, kind, w, role in methods:
    put(va, f"A{r}", name, bold=True)
    put(va, f"B{r}", f"={metric}", fmt=F_PX if kind == "eq" else F_INR)
    put(va, f"C{r}", basis_txt)
    put(va, f"D{r}", f"=Multiples!{mcol}20", color=GREEN, fmt=F_X)
    put(va, f"E{r}", f"=Multiples!{mcol}16", color=GREEN, fmt=F_X)
    put(va, f"F{r}", f"=Multiples!{mcol}21", color=GREEN, fmt=F_X)
    put(va, f"G{r}", w, color=BLUE, fmt=F_PCT0, fill=YELLOW, align="center")
    put(va, f"H{r}", 0.0, color=BLUE, fmt='0%;(0%);0%', fill=YELLOW, align="center")
    for col, mc in zip("IJK", "DEF"):
        if kind == "eq":
            f = f"={mc}{r}*(1+$H{r})*$B{r}"
        else:
            f = f"=({mc}{r}*(1+$H{r})*$B{r}-$B$7)/$B$6"
        put(va, f"{col}{r}", f, fmt=F_INR)
    put(va, f"L{r}", f"=J{r}/$B$5-1", fmt=F_PCT)
    put(va, f"M{r}", role, wrap=True)
    va.row_dimensions[r].height = 28
put(va, "A26", "Weighted blend (₹ per share)", bold=True, fill=TGT)
for col in "BCDEF":
    put(va, f"{col}26", None, fill=TGT)
put(va, "G26", "=SUM(G20:G25)", fmt=F_PCT0, bold=True, fill=TGT, align="center")
put(va, "H26", '=IF(ROUND(G26,4)=1,"OK","Weights ≠ 100%")', fill=TGT, align="center")
for col in "IJK":
    put(va, f"{col}26", f"=SUMPRODUCT($G$20:$G$25,{col}20:{col}25)/SUM($G$20:$G$25)", fmt=F_INR, bold=True, fill=TGT)
put(va, "L26", "=J26/$B$5-1", fmt=F_PCT, bold=True, fill=TGT)
put(va, "M26", "Football-field range = 25th–75th percentile blend", fill=TGT, wrap=True)

put(va, "A28", "C. Implied enterprise value → equity value → share price (median multiple, step 13–15)", bold=True, fill=SUB, border=False)
header(va, 29, ["Method", "Median multiple applied", "Implied EV (₹ Cr)", "Less: net debt (₹ Cr)", "Implied equity value (₹ Cr)",
                "Implied share price (₹)", "Current price (₹)", "Premium / (discount) of implied vs current"], height=48)
for i, (r, name, metric, basis_txt, mcol, kind, w, role) in enumerate(methods):
    rr = 30 + i
    put(va, f"A{rr}", name, bold=True)
    put(va, f"B{rr}", f"=E{r}*(1+H{r})", fmt=F_X)
    if kind == "ev":
        put(va, f"C{rr}", f"=B{rr}*B{r}", fmt=F_INR)
        put(va, f"D{rr}", "=$B$7", fmt=F_INR1)
        put(va, f"E{rr}", f"=C{rr}-D{rr}", fmt=F_INR)
    else:
        base = {"P/E": "$B$11", "P/Sales": "$B$8", "P/B": "$B$12"}[name]
        put(va, f"E{rr}", f"=B{rr}*{base}", fmt=F_INR)
        put(va, f"D{rr}", "=$B$7", fmt=F_INR1)
        put(va, f"C{rr}", f"=E{rr}+D{rr}", fmt=F_INR)
    put(va, f"F{rr}", f"=E{rr}/$B$6", fmt=F_INR)
    put(va, f"G{rr}", "=$B$5", fmt=F_PX)
    put(va, f"H{rr}", f"=F{rr}/G{rr}-1", fmt=F_PCT)
put(va, "A36", "Weighted blend", bold=True, fill=TGT)
put(va, "B36", None, fill=TGT)
put(va, "C36", "=E36+D36", fmt=F_INR, fill=TGT, bold=True)
put(va, "D36", "=$B$7", fmt=F_INR1, fill=TGT)
put(va, "E36", "=F36*$B$6", fmt=F_INR, fill=TGT, bold=True)
put(va, "F36", "=J26", fmt=F_INR, fill=TGT, bold=True)
put(va, "G36", "=$B$5", fmt=F_PX, fill=TGT)
put(va, "H36", "=F36/G36-1", fmt=F_PCT, fill=TGT, bold=True)

put(va, "A39", "D. Sensitivity — implied share price vs. multiple (no premium/discount applied)", bold=True, fill=SUB, border=False)
put(va, "A40", "EV/EBITDA multiple (x)", bold=True, fill=GREY)
put(va, "A41", "Implied share price (₹)", bold=True)
put(va, "A42", "Upside / (downside) vs current", bold=True)
for i, m in enumerate(range(24, 46, 2)):
    col = get_column_letter(2 + i)
    put(va, f"{col}40", m, color=BLUE, fmt=F_X, fill=GREY, align="center")
    put(va, f"{col}41", f"=({col}40*$B$9-$B$7)/$B$6", fmt=F_INR)
    put(va, f"{col}42", f"={col}41/$B$5-1", fmt=F_PCT)
put(va, "A44", "P/E multiple (x)", bold=True, fill=GREY)
put(va, "A45", "Implied share price (₹)", bold=True)
put(va, "A46", "Upside / (downside) vs current", bold=True)
for i, m in enumerate(range(36, 68, 4)):
    col = get_column_letter(2 + i)
    put(va, f"{col}44", m, color=BLUE, fmt=F_X, fill=GREY, align="center")
    put(va, f"{col}45", f"={col}44*$B$13", fmt=F_INR)
    put(va, f"{col}46", f"={col}45/$B$5-1", fmt=F_PCT)
put(va, "A48", "Selection logic (step 12): EV/EBITDA is primary because it neutralises leverage and depreciation differences and every peer has positive, comparable-quality EBITDA; P/E is secondary. EV/Sales and P/Sales ignore margin differences; P/B is not meaningful for a business with >50% ROE.",
    border=False, italic=True, size=9)
widths(va, {"A": 42, "B": 15, "C": 18, "D": 15, "E": 17, "F": 15, "G": 12, "H": 18, "I": 15, "J": 15, "K": 15, "L": 15, "M": 52})

# ----------------------------------------------------------------------------------
# Sheet: Summary (placed first)
# ----------------------------------------------------------------------------------
su = wb.create_sheet("Summary", 0)
title(su, "Britannia Industries — Comparable Company (Trading Comps) Valuation",
      "Trailing (TTM to Sep-2026) multiples of 6 listed Indian packaged-food / staples peers. Market data as of c. 8–11 Dec 2026. ₹ Crore unless stated.")
put(su, "A4", "Headline result", bold=True, fill=SUB, border=False)
kv = [
    (5, "Current share price (₹)", "=Valuation!B5", F_PX),
    (6, "Weighted implied price – 25th percentile (₹)", "=Valuation!I26", F_INR),
    (7, "Weighted implied price – median (₹)", "=Valuation!J26", F_INR),
    (8, "Weighted implied price – 75th percentile (₹)", "=Valuation!K26", F_INR),
    (9, "Upside / (downside) at median vs current", "=Valuation!L26", F_PCT),
    (10, "Britannia EV/EBITDA vs peer median", "=Multiples!H6/Multiples!H16-1", F_PCT),
    (11, "Britannia P/E vs peer median", "=Multiples!E6/Multiples!E16-1", F_PCT),
]
for r, lab, f, fmt in kv:
    put(su, f"A{r}", lab, bold=(r in (7, 9)))
    put(su, f"B{r}", f, color=GREEN, fmt=fmt, bold=(r in (7, 9)))
put(su, "A12", "Read-out")
put(su, "B12", '=IF(Valuation!J26>Valuation!B5*1.1,"Trades below peer-implied value (>10% upside)",IF(Valuation!J26<Valuation!B5*0.9,"Trades above peer-implied value (>10% downside)","Broadly in line with peer-implied value (±10%)"))')
su.merge_cells("B12:E12")

put(su, "A14", "Football field — implied share price by method (₹)", bold=True, fill=SUB, border=False)
header(su, 15, ["Method", "25th percentile", "Median", "75th percentile", "Current price", "Weight"], height=30)
ff = [(16, "P/E", 20), (17, "EV/EBITDA", 21), (18, "EV/EBIT", 22), (19, "EV/Sales", 23), (20, "Weighted blend", 26)]
for r, lab, vr in ff:
    put(su, f"A{r}", lab, bold=(r == 20), fill=TGT if r == 20 else None)
    put(su, f"B{r}", f"=Valuation!I{vr}", color=GREEN, fmt=F_INR, fill=TGT if r == 20 else None)
    put(su, f"C{r}", f"=Valuation!J{vr}", color=GREEN, fmt=F_INR, fill=TGT if r == 20 else None)
    put(su, f"D{r}", f"=Valuation!K{vr}", color=GREEN, fmt=F_INR, fill=TGT if r == 20 else None)
    put(su, f"E{r}", "=Valuation!$B$5", color=GREEN, fmt=F_INR, fill=TGT if r == 20 else None)
    put(su, f"F{r}", f"=Valuation!G{vr}", color=GREEN, fmt=F_PCT0, fill=TGT if r == 20 else None, align="center")

bar = BarChart()
bar.type = "col"
bar.grouping = "clustered"
bar.title = "Implied share price vs current (₹)"
bar.y_axis.title = "₹ per share"
cats = Reference(su, min_col=1, min_row=16, max_row=20)
for col in (2, 3, 4):
    bar.add_data(Reference(su, min_col=col, min_row=15, max_row=20), titles_from_data=True)
bar.set_categories(cats)
line = LineChart()
line.add_data(Reference(su, min_col=5, min_row=15, max_row=20), titles_from_data=True)
line.set_categories(cats)
bar += line
bar.roundedCorners = False
bar.x_axis.delete = False
bar.y_axis.delete = False
bar.legend.position = "b"
bar.legend.overlay = False
bar.title.overlay = False
bar.y_axis.title.overlay = False
bar.height = 8.5
bar.width = 17
su.add_chart(bar, "H4")

put(su, "A22", "Peer multiples snapshot (TTM)", bold=True, fill=SUB, border=False)
header(su, 23, ["Company", "P/E", "EV/EBITDA", "EV/EBIT", "EV/Sales", "EBITDA margin", "Rev. growth (qtr)", "ROCE"], height=30)
snap_rows = [(24, 6), (25, 8), (26, 9), (27, 10), (28, 11), (29, 12), (30, 13)]
for r, src in snap_rows:
    fill = TGT if src == 6 else None
    put(su, f"A{r}", f"=Multiples!A{src}", color=GREEN, bold=(src == 6), fill=fill)
    put(su, f"B{r}", f"=Multiples!E{src}", color=GREEN, fmt=F_X, fill=fill)
    put(su, f"C{r}", f"=Multiples!H{src}", color=GREEN, fmt=F_X, fill=fill)
    put(su, f"D{r}", f"=Multiples!I{src}", color=GREEN, fmt=F_X, fill=fill)
    put(su, f"E{r}", f"=Multiples!J{src}", color=GREEN, fmt=F_X, fill=fill)
    put(su, f"F{r}", f"='Operating Comps'!D{src}", color=GREEN, fmt=F_PCT, fill=fill)
    put(su, f"G{r}", f"='Operating Comps'!B{src}", color=GREEN, fmt=F_PCT, fill=fill)
    put(su, f"H{r}", f"='Operating Comps'!H{src}", color=GREEN, fmt=F_PCT, fill=fill)
put(su, "A31", "Peer median", bold=True, fill=SUB)
put(su, "B31", "=Multiples!E16", color=GREEN, fmt=F_X, fill=SUB)
put(su, "C31", "=Multiples!H16", color=GREEN, fmt=F_X, fill=SUB)
put(su, "D31", "=Multiples!I16", color=GREEN, fmt=F_X, fill=SUB)
put(su, "E31", "=Multiples!J16", color=GREEN, fmt=F_X, fill=SUB)
put(su, "F31", "='Operating Comps'!D16", color=GREEN, fmt=F_PCT, fill=SUB)
put(su, "G31", "='Operating Comps'!B16", color=GREEN, fmt=F_PCT, fill=SUB)
put(su, "H31", "='Operating Comps'!H16", color=GREEN, fmt=F_PCT, fill=SUB)

put(su, "A33", "Key caveats", bold=True, fill=SUB, border=False)
cav = [
    "1. Data are compiled from public aggregators (Screener, ValueResearch, StockAnalysis, Finology) and company results coverage, not a Bloomberg/CapIQ feed. Several inputs are derived or estimated – see yellow cells on 'Financials' and the 'Sources & Notes' tab. Verify against filings before relying on the output.",
    "2. Only six peers pass the screen; Marico and Dabur are staples/personal-care-led rather than pure food, and Bikaji / Mrs Bectors are small caps. With n = 6, the 25th–75th percentile range is wide and the median is sensitive to one or two names.",
    "3. All multiples are trailing (TTM Sep-26). No forward multiples are mixed in. Britannia's latest quarter showed EBITDA margin compression (18.2% vs 19.7%), so TTM EBITDA may not reflect the run-rate.",
    "4. Britannia net debt uses reported borrowings and cash only; any liquid investments held outside 'cash' would raise equity value modestly. Other-income and leases are not adjusted for consistently across companies.",
    "5. This is a relative-valuation cross-check, not a recommendation; it says how the market prices similar companies, not whether those prices are right.",
]
for i, t in enumerate(cav):
    r = 34 + i
    put(su, f"A{r}", t, wrap=True, border=False)
    su.merge_cells(f"A{r}:H{r}")
    su.row_dimensions[r].height = 42
widths(su, {"A": 50, "B": 16, "C": 14, "D": 15, "E": 14, "F": 14, "G": 16, "H": 12})

# ----------------------------------------------------------------------------------
# Sheet: Sources & Notes
# ----------------------------------------------------------------------------------
sn = wb.create_sheet("Sources & Notes")
title(sn, "Sources, derivations and data-quality flags",
      "Basis: Reported = taken directly from a source; Derived = computed from reported items; Estimate = analyst assumption (verify).")
header(sn, 4, ["Company", "Item", "Value used", "Source", "As of", "Basis"], height=28)
srcs = [
    ("Britannia", "Quarterly revenue, PBT, net profit (Q3 FY26–Q2 FY27)", "TTM revenue ₹20,287 Cr; PAT ₹2,671 Cr", "NSE filings via MyAlgoMate results table", "Q2 FY27 (5-Nov-2026)", "Reported"),
    ("Britannia", "EBITDA by quarter (ex other income)", "980 / 853 / 840 / 1,021 → ₹3,694 Cr", "Company results coverage (Zee Business, Sahi, MultiBagg, Swastika)", "Q3 FY26–Q2 FY27", "Reported (Q3 FY26 'adjusted')"),
    ("Britannia", "Share price / market cap", "₹4,907.40; mcap shown ₹1,17,807 Cr by ValueResearch", "ValueResearch (11-Dec-2026 13:09 IST)", "11-Dec-2026", "Reported"),
    ("Britannia", "Shares outstanding", "24.09 Cr", "Q2 FY27 profit ₹720.97 Cr ÷ EPS ₹29.93", "Q2 FY27", "Derived"),
    ("Britannia", "Debt ₹1,346 Cr; cash ₹91 Cr; BVPS ₹155.41", "see Market Data", "Finology Ticker; Screener book value ~₹155", "Latest (Mar-26 basis)", "Reported – may omit investments/leases"),
    ("Britannia", "TTM D&A → EBIT", "₹360 Cr", "Analyst estimate from Q2 FY27 EBITDA-to-PBT bridge", "—", "Estimate"),
    ("Nestle India", "Price ₹1,279.20; shares 192.83 Cr", "mcap ≈ ₹2.47 lakh Cr", "ICICIdirect (11-Dec-2026); Finology share count", "11-Dec-2026", "Reported"),
    ("Nestle India", "TTM revenue ₹25,581 Cr; P/E 63.1x; EV/EBITDA 41.2x; BVPS ~₹30", "EBITDA & net profit backed out", "ValueResearch (8-Dec-2026); Groww/Screener for BVPS", "8-Dec-2026", "Derived"),
    ("Nestle India", "Debt ₹24 Cr; cash ₹1,341 Cr", "see Market Data", "Finology Ticker", "Latest", "Reported"),
    ("Tata Consumer", "Price ₹1,146; shares 98.95 Cr", "mcap ≈ ₹1.13 lakh Cr", "Screener snapshot (exact date not displayed)", "c. Dec-2026", "Reported – verify date"),
    ("Tata Consumer", "FY26 revenue/EBITDA/EBIT/net income; cash & debt", "19,390 / 2,645 / 1,991 / 1,468; cash 2,292, debt 2,576", "StockAnalysis statistics page (revenue derived from EV/Sales 5.88)", "FY26", "Reported / Derived"),
    ("Tata Consumer", "H1 FY27 revenue 11,010; EBITDA 1,523; net profit 897 and YoY growth", "roll-forward to TTM Sep-26", "Company Q2 FY27 results release (26-Oct-2026)", "Q2 FY27", "Reported; TTM is Derived"),
    ("Marico", "Price ₹932.15; shares 129.43 Cr", "mcap ≈ ₹1.21 lakh Cr", "Rupeezy (10-Dec-2026); ValueResearch", "10-Dec-2026", "Reported"),
    ("Marico", "TTM revenue ₹14,724 Cr; EPS ₹15.52; BVPS ₹36.42", "—", "ValueResearch (23-Nov-2026); Rupeezy; Groww", "Nov–Dec 2026", "Reported"),
    ("Marico", "EBITDA / EBIT margins 17.4% / 15.9%", "applied to TTM Sep-26 revenue", "roic.ai TTM to Jun-2026", "Jun-26 TTM", "Derived – margins may have compressed in Sep qtr"),
    ("Dabur", "Price ₹401.25; revenue ₹13,924 Cr; EPS ₹11.5; BVPS ₹64.8; shares 177.41 Cr", "—", "ValueResearch (11-Dec-2026)", "11-Dec-2026", "Reported"),
    ("Dabur", "Debt ₹950 Cr; cash ₹2,656 Cr", "—", "StockAnalysis statistics (earlier balance sheet)", "Latest available", "Reported – may be stale"),
    ("Dabur", "EBITDA / EBIT margin", "18.2% / 15.1%", "Q2 FY27 EBITDA margin 18.1%; ValueResearch TTM EBIT margin 15.1%", "Q2 FY27", "Estimate"),
    ("Bikaji", "Price ₹497.40; shares 25.07 Cr; EPS ₹10.5; BVPS ₹70.91; debt ₹188 Cr; cash ₹248 Cr", "—", "Finology Ticker (11-Dec-2026)", "11-Dec-2026", "Reported"),
    ("Bikaji", "TTM revenue ₹3,184 Cr", "—", "ValueResearch (23-Nov-2026); ties to quarterly sum", "Q2 FY27", "Reported"),
    ("Bikaji", "EBITDA margin 13.0%; D&A ₹108 Cr", "—", "H1 FY27 company results; Sovrenn quarterly depreciation", "H1 FY27", "Estimate"),
    ("Mrs Bectors", "Price ₹239; mcap ₹7,346 Cr; P/E 46.5x; BVPS ₹43.4", "shares ≈ 30.74 Cr", "Screener snapshot (exact date not displayed)", "c. Dec-2026", "Reported – verify date"),
    ("Mrs Bectors", "TTM revenue", "₹2,119 Cr (Jun-26 TTM) + Q2 FY27 630.5 − Q2 FY26 551.4", "ValueResearch; company Q2 FY27 results", "Q2 FY27", "Derived"),
    ("Mrs Bectors", "Debt ₹139 Cr; cash ₹264 Cr; EBITDA margin 13.1%; D&A ₹61 Cr", "—", "Sovrenn consolidated Q2 FY27; D&A is an estimate", "Sep-26", "Reported / Estimate"),
    ("All", "Latest-quarter growth (Q2 FY27 YoY)", "see Financials H:I", "Company results coverage; Marico revenue growth = 3,950/3,482−1 (Groww; Google Finance)", "Q2 FY27", "Reported / Derived"),
    ("Excluded", "ITC, Hindustan Unilever, Patanjali Foods", "not in statistics", "Screened out on business mix / comparability (see Peer Selection)", "—", "Judgement"),
]
for i, row in enumerate(srcs):
    r = 5 + i
    for col, v in zip("ABCDEF", row):
        put(sn, f"{col}{r}", v, wrap=True)
    sn.row_dimensions[r].height = 40
    if row[5].startswith("Estimate") or "Estimate" in row[5]:
        sn[f"F{r}"].fill = YELLOW
widths(sn, {"A": 16, "B": 52, "C": 38, "D": 52, "E": 18, "F": 30})
sn.freeze_panes = "A5"

# tab colors & order
wb._sheets = [wb["Summary"], wb["Peer Selection"], wb["Market Data"], wb["Financials"], wb["Multiples"],
              wb["Operating Comps"], wb["Valuation"], wb["Sources & Notes"]]
wb["Summary"].sheet_properties.tabColor = "1F3864"
for n in ("Market Data", "Financials"):
    wb[n].sheet_properties.tabColor = "2E75B6"
for n in ("Multiples", "Operating Comps", "Valuation"):
    wb[n].sheet_properties.tabColor = "548235"
for _ws in wb.worksheets:
    _ws.page_setup.orientation = "landscape"
    _ws.page_setup.fitToWidth = 1
    _ws.page_setup.fitToHeight = 0
    _ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save("Britannia_Comparable_Company_Analysis.xlsx")
print("saved")
