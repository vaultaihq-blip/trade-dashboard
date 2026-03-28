# Open Issues

## Priority bugs
1. Previous runtime bug:
   - `TypeError: Cannot read properties of undefined (reading 'fees')`
   - likely caused by rows or grouped day summaries not always having normalized fees
   - parser and daily aggregation need defensive guards

2. Current import logic still needs real-world validation against your broker exports.
   - especially for `.xlsx`
   - especially for alternate column names like:
     - `Avg. Price`
     - `Exec Time`
     - `Symbol/Contract`
     - broker-specific fee columns

## UI / workflow gaps still to address
1. Day Review must have a day selector timeline.
2. Day Review must analyze only the selected day.
3. Behavior Score must use selected-day data, not global month data.
4. Behavior Score bars must use red → yellow → green gradient.
5. Best improvement opportunity must refer only to the selected day.
6. Trader Profile should refer to market-hour periods instead of only local clock windows.
7. Real 24h clock labels should remain visible where useful.
8. Setup Review must be aggregated by ticker.
9. Setup Review needs:
   - legend for A/B/C
   - total ticker PnL
   - expandable ticker analysis
10. Position Size tab needs a Fees Calculator with:
   - shares input
   - sell price input
   - sell percentage selector
   - one-way cost
   - round-trip cost
   - break-even cents/share
   - net PnL based on chosen sell %

## Technical debt
1. Parser logic should be split into smaller reusable functions.
2. Calendar logic, analytics logic, and UI logic should be separated over time.
3. Progress component may need extension or replacement if it cannot support custom gradient indicator styling cleanly.
4. Some current analytics use placeholder heuristics and should be converted to fully data-driven calculations where possible.
5. Need proper test samples from your real exported files.

## Recommended next implementation order
1. Stabilize file parsing and fees normalization
2. Add selected-day timeline + selected-day review
3. Fix Behavior Score color system
4. Add Fees Calculator
5. Convert time references to market-hour format
6. Aggregate Setup Review by ticker with expansion
