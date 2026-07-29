# PE Waterfall Distribution Calculator

VBA-based waterfall distribution calculator for private equity fund accounting. Handles both European (whole-fund) and American (deal-by-deal) waterfall structures with multi-tier carried interest, GP catch-up, clawback provisions, and the usual headaches that come with LP/GP splits.

## What it does

Calculates LP/GP profit distributions through a standard PE waterfall:

1. **Return of Capital** - LPs get their money back first
2. **Preferred Return** - Hurdle rate (typically 8%) compounded on contributed capital
3. **GP Catch-Up** - GP "catches up" to their carried interest percentage
4. **Carried Interest** - Remaining profits split per fund terms (supports tiered carry)

Supports:
- European (whole-fund) waterfalls - aggregated across all deals before splitting
- American (deal-by-deal) waterfalls - each deal runs its own waterfall, then netting at fund level
- Compounding options: daily, quarterly, annual on the pref
- Multi-tier carry schedules (e.g. 20% to 2x, 25% to 3x, 30% above 3x)
- GP clawback true-up at fund termination
- Standard fund metrics: IRR, TVPI, DPI, RVPI

## Setup

1. Open the workbook (or import the `.bas` files into your own workbook)
2. Make sure you have a **Config** sheet with fund terms (hurdle rate, carry %, catch-up split, etc.) - see `FundConfig.bas` for the expected layout
3. Put your deal data in the **Deals** sheet - one row per deal with columns for committed capital, called capital, distributions, FMV, inception date
4. Cashflows go in the **Cashflows** sheet - DealName, Date, Amount (negative = contributions, positive = distributions)
5. Run `CalculateWaterfall` from the ribbon (Alt+F8) or wire it up to a button

The output sheets (DistributionSchedule, CashflowSummary) get created/overwritten each run.

## Config Sheet Layout

| Parameter | Cell | Example |
|---|---|---|
| Fund Name | B2 | Fund VII |
| Waterfall Type | B3 | European or American |
| Hurdle Rate | B4 | 0.08 |
| Compounding | B5 | Annual / Quarterly / Daily |
| Catch-Up % | B6 | 1.00 |
| GP Commitment % | B7 | 0.02 |
| Carry Tier 1 Rate | B8 | 0.20 |
| Carry Tier 1 Ceiling (multiple) | B9 | 2.0 |
| Carry Tier 2 Rate | B10 | 0.25 |
| Carry Tier 2 Ceiling | B11 | 3.0 |
| Carry Tier 3 Rate | B12 | 0.30 |

Leave ceiling blank for the last tier (no cap).

## Notes

- The IRR calc uses Newton's method - it'll iterate up to 1000 times. If your cashflows are weird it might not converge, in which case it returns -999.
- American waterfall netting handles the case where early deal gains generated carry but later losses mean the GP got overpaid. That's what the clawback is for.
- All dates should be Excel serial dates. Don't paste text dates or it'll break.

## Also in this repo

`src/FileIndexBuilder.bas`, `src/FileIndexSearch.bas` and
`src/FileIndexCache.bas` are a standalone set of modules, unrelated to the
waterfall maths: point them at a folder and they index every file underneath it
into a searchable Excel table - clickable links to the file and its folder,
dates, and the folder branch split into columns so you can filter to a branch.
The index is cached in an Access database, so refreshes only re-read the folders
that changed. Useful for finding the deal docs behind the numbers. See
[docs/FILE_INDEX.md](docs/FILE_INDEX.md).

## License

MIT License

Copyright (c) 2026

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
