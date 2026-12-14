# Britannia Industries – Comparable Company (Trading Comps) Valuation

Excel model estimating Britannia's value from how the market prices similar listed Indian packaged-food / staples companies.

**Deliverable:** `Britannia_Comparable_Company_Analysis.xlsx`

## Headline (market data c. 8–11 Dec 2026)
- Share price ₹4,907; weighted peer-implied value ≈ ₹5,477 at the median (25th–75th pct ₹4,556–₹6,372), ~12% above market.
- Britannia trades ~7% below peer-median EV/EBITDA (32.3x vs 34.7x) and ~18% below on P/E.

## Workbook tabs
Summary · Peer Selection · Market Data · Financials · Multiples · Operating Comps · Valuation · Sources & Notes

## Method
1. Screened 9 candidates on industry, business model, geography, size, growth, profitability → 6 peers (Nestle India, Tata Consumer, Marico, Dabur, Bikaji, Mrs Bectors). ITC, HUL, Patanjali Foods excluded.
2. All multiples are **trailing (TTM to Sep-2026)**; no forward multiples mixed in.
3. P/E, P/B, P/Sales, EV/EBITDA, EV/EBIT, EV/Sales; median/mean/min/max/quartiles of peers.
4. Weighted blend: EV/EBITDA 40%, P/E 30%, EV/EBIT 20%, EV/Sales 10% (editable yellow cells).
5. Implied EV → equity value → per-share price vs current.

## Colour code
Blue = hardcoded input · Black = formula · Green = cross-sheet link · Yellow = analyst assumption/estimate.

## Data caveats
Compiled from public aggregators (Screener, ValueResearch, StockAnalysis, Finology) and results coverage – not a Bloomberg/CapIQ feed. Several inputs are derived or estimated (see `Financials` rows 17–44 and `Sources & Notes`). Verify against filings before use. Tata Consumer and Mrs Bectors price dates were not shown by the source. Small peer set (n=6). Not investment advice.

## Rebuild
```bash
pip install -r requirements.txt
python scripts/build_workbook.py   # run from repo root; writes the .xlsx
```
Open the result in Excel (or recalc in LibreOffice) so formula values are cached.
