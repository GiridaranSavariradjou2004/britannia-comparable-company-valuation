
# Britannia Industries – Comparable Company (Trading Comps) Valuation

An Excel-based relative valuation of **Britannia Industries Ltd** (NSE: BRITANNIA). It prices Britannia off the trailing multiples of six listed Indian packaged-food and staples peers, then derives an implied value-per-share range and compares it with the current market price.

> Educational portfolio project. Not investment advice.

---

## Headline result

| Metric | Value |
|---|---|
| Current share price (11 Dec 2026) | ₹4,907 |
| Peer-implied price – 25th percentile | ₹4,556 |
| **Peer-implied price – median** | **₹5,477** |
| Peer-implied price – 75th percentile | ₹6,372 |
| Upside at median vs current price | **+11.6%** |
| Britannia EV/EBITDA vs peer median | **-6.9%** (32.3x vs 34.7x) |
| Britannia P/E vs peer median | **-17.6%** (44.3x vs 53.7x) |

**Read-out:** Britannia trades at a modest discount to peers on EV/EBITDA and a wider one on P/E, so the peer-implied value sits above the current price. Because only six peers are used, the 25th–75th percentile range is wide and the median is sensitive to one or two names. Treat the result as a relative-valuation cross-check, not a price target.

---

## Screenshots

![Summary and football field](docs/screenshots/summary.png)

![Multiples](docs/screenshots/multiples.png)

![Valuation](docs/screenshots/valuation.png)

---

## Methodology

| Step | What was done | Sheet |
|---|---|---|
| 1–3 | Chose Britannia as target; screened candidates on industry, business model, geography, size, growth and profitability | `Peer Selection` |
| 4–5 | Collected share price, market cap, debt, cash, EV, revenue, EBITDA, EBIT, net profit and book equity | `Market Data`, `Financials` |
| 6–8 | Calculated equity multiples (P/E, P/B, P/Sales) and EV multiples (EV/EBITDA, EV/EBIT, EV/Sales), all on a **trailing (TTM to Sep-2026)** basis with no forward multiples mixed in | `Multiples` |
| 9 | Built the peer table with median, mean, min, max, 25th and 75th percentile | `Multiples` |
| 10–11 | Compared growth, margins, ROE/ROCE, leverage and size; explained each peer's premium or discount | `Operating Comps` |
| 12 | Selected EV/EBITDA as the primary multiple, with P/E secondary | `Valuation` |
| 13–15 | Applied the multiples to Britannia's TTM metrics → implied EV / equity value → implied share price vs market | `Valuation`, `Summary` |

### Peer selection (weighted scoring, 1–5)

Criterion weights: Industry 25% · Business model 20% · Geography 10% · Size 15% · Growth 15% · Profitability 15%. Inclusion threshold: weighted score ≥ 3.0.

| Company | Score | Decision | Reason |
|---|---|---|---|
| Nestle India | 4.20 | Include | Closest scale/quality benchmark in mass-market branded packaged food |
| Tata Consumer Products | 4.15 | Include | Similar market cap, branded foods and beverages, double-digit growth |
| Bikaji Foods | 3.65 | Include | Direct packaged-snack peer; much smaller |
| Marico | 3.45 | Include | Similar-size staples brand owner with a foods push |
| Mrs Bectors Food | 3.45 | Include | Most direct listed biscuit/bakery competitor; small cap |
| Dabur India | 3.15 | Include | Large branded-FMCG comparable; foods is a minority of sales |
| Hindustan Unilever | 2.95 | Exclude | Home and personal-care dominated; demerger distorts trailing financials |
| Patanjali Foods | 2.85 | Exclude | Commodity edible-oil-led; ~4–5% EBITDA margin |
| ITC | 2.60 | Exclude | Tobacco drives earnings and valuation |

Unlisted or global biscuit makers (Parle, Mondelez India, etc.) were not considered.

---

## Trading multiples (TTM)

| Company | P/E | EV/EBITDA | EV/EBIT | EV/Sales | EBITDA margin | ROCE |
|---|---|---|---|---|---|---|
| **Britannia** | 44.3x | 32.3x | 35.8x | 5.9x | 18.2% | 65.5% |
| Nestle India | 60.5x | 39.5x | 42.8x | 9.6x | 24.3% | 98.7% |
| Tata Consumer | 69.6x | 39.5x | 51.1x | 5.5x | 13.9% | 9.8% |
| Marico | 60.1x | 46.4x | 50.8x | 8.1x | 17.4% | 44.5% |
| Dabur India | 34.9x | 27.4x | 33.0x | 5.0x | 18.2% | 16.9% |
| Bikaji Foods | 47.4x | 30.0x | 40.6x | 3.9x | 13.0% | 15.6% |
| Mrs Bectors | 46.5x | 25.1x | 31.8x | 3.3x | 13.1% | 15.4% |
| **Peer median** | **53.7x** | **34.7x** | **41.7x** | **5.2x** | 15.7% | 16.2% |

## Implied valuation by method

| Method | Weight | 25th pct | Median | 75th pct |
|---|---|---|---|---|
| EV/EBITDA (primary) | 40% | ₹4,250 | ₹5,274 | ₹6,005 |
| P/E | 30% | ₹5,179 | ₹5,955 | ₹6,694 |
| EV/EBIT | 20% | ₹4,782 | ₹5,719 | ₹6,699 |
| EV/Sales | 10% | ₹3,460 | ₹4,366 | ₹6,213 |
| **Weighted blend** | 100% | **₹4,556** | **₹5,477** | **₹6,372** |

P/Sales and P/B are calculated but given 0% weight. EV/Sales and P/Sales ignore margin differences between companies, and P/B is not meaningful for a business with ROE above 50% and high payouts.

A sensitivity table on the `Valuation` sheet shows implied share price across EV/EBITDA of 24x–44x (₹3,628–₹6,695) and P/E of 36x–64x (₹3,991–₹7,095).

### Why peers trade at a premium or discount

- **Premium: Nestle, Marico, Tata Consumer.** Nestle has the highest margin and ROCE in the set, net cash and a global parent. Marico has the highest EV/EBITDA, with ROCE of ~44% and double-digit growth. Tata Consumer has the highest P/E, driven by growth and portfolio optionality rather than returns (ROCE ~10%).
- **Discount: Dabur, Bikaji, Mrs Bectors.** Dabur has weaker margin momentum, a lower ROCE and foods as a small share of sales. Bikaji and Mrs Bectors are small caps (Mrs Bectors is partly contract manufacturing/B2B with ~13% margin).
- **Britannia.** The case for a premium: #1 revenue growth in the set (15.6% latest quarter), ROE ~71%, low leverage and category leadership. The case against: EBITDA margin fell to 18.2% from 19.7%, and profit growth lags sales. An in-line to slight premium to the median is defensible, so the base case applies a 0% adjustment.

---

## Key assumptions

| Item | Setting |
|---|---|
| Valuation basis | Trailing twelve months to Sep-2026 for all companies |
| Market data date | c. 8–11 Dec 2026 |
| Multiple statistics | 25th percentile / median / 75th percentile, **excluding Britannia** |
| Weights | EV/EBITDA 40%, P/E 30%, EV/EBIT 20%, EV/Sales 10% |
| Premium/(discount) applied to peer multiples | 0% (base case) |
| Britannia net debt | ₹1,255 cr (debt ₹1,346 cr less cash ₹91 cr) |
| Britannia shares | 24.09 cr (Q2 FY27 profit ÷ EPS) |

---

## Workbook structure

| Sheet | Purpose |
|---|---|
| `Summary` | Headline result, football-field chart, peer multiples snapshot, key caveats |
| `Peer Selection` | Weighted similarity scoring, include/exclude decisions and rationale |
| `Market Data` | Share price, shares, market cap, debt, cash, net debt, enterprise value |
| `Financials` | TTM revenue, EBITDA, EBIT, net profit, book equity, derivation inputs |
| `Multiples` | All six multiples plus peer statistics and Britannia's premium/discount |
| `Operating Comps` | Growth, margins, ROE/ROCE, leverage; premium/discount commentary |
| `Valuation` | Multiples applied to Britannia, EV → equity → price bridge, sensitivity tables |
| `Sources & Notes` | Source, date and basis (Reported / Derived / Estimate) for every input |

**Colour code:** blue = hard-coded input · black = formula · yellow = analyst estimate or assumption.

---

## How to use

1. Open `models/Britannia_Comparable_Company_Analysis.xlsx` in Excel.
2. Update share prices on `Market Data` and TTM figures on `Financials` (yellow cells are estimates).
3. Adjust the method weights and the premium/(discount) inputs on `Valuation`.
4. Everything, including the football-field chart on `Summary`, recalculates automatically.

---

## Limitations

- **Data quality:** inputs come from public aggregators (Screener, ValueResearch, StockAnalysis, Finology) and company results coverage, not a Bloomberg or CapIQ feed. Several inputs are derived or estimated (for example D&A, and some EBITDA/EBIT margins). Verify against filings before relying on the output.
- **Small peer set:** with n = 6, the percentile range is wide and the median is sensitive to one or two names. Marico and Dabur are staples/personal-care-led rather than pure food, and Bikaji and Mrs Bectors are small caps.
- **Trailing basis only:** no forward multiples are used. Britannia's latest quarter showed margin compression, so TTM EBITDA may not reflect the current run-rate.
- **Net debt:** uses reported borrowings and cash only. Liquid investments held outside "cash" would raise Britannia's equity value modestly. No consistent adjustment is made for leases, minority interest or other income.
- **Price dates:** Tata Consumer and Mrs Bectors prices are from a Screener snapshot with no displayed date (marked "verify" in `Market Data`).
- **Relative, not intrinsic:** this shows how the market prices similar companies, not whether those prices are right. If the whole sector is richly valued, a comps approach inherits that.

---

## Relationship to the DCF (Project 2)

My separate DCF valuation of Britannia gives a much lower value (~₹2,152 per share). The two methods answer different questions: the DCF values the cash flows under explicit growth and discount-rate assumptions, while comps show how the market currently prices similar companies. A large gap between them indicates that Indian packaged-food stocks trade at rich multiples relative to a conservative intrinsic-value estimate.

## Data sources

Screener.in · ValueResearch · StockAnalysis · Finology · roic.ai · Rupeezy · company results releases and NSE filings. Full source, date and basis (Reported / Derived / Estimate) for each input is in the `Sources & Notes` sheet.

## Disclaimer

For educational purposes only. This is not investment advice or a recommendation to buy or sell any security.
