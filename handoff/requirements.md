# Trade Dashboard Requirements

## Goal
Build a React/TypeScript trading dashboard that imports trade files, computes performance metrics, and presents the results in a TraderVue-style workflow.

## Current app baseline
The current baseline is `src/TradeDashboard.tsx` and must be preserved where possible rather than rewritten from scratch.

## Core requirements

### 1. Import and parsing
- Support importing:
  - `.xlsx`
  - `.xls`
  - `.csv`
  - `.txt`
- Accept broker exports with varying column names.
- Normalize at minimum:
  - date
  - time
  - ticker / symbol
  - side / action
  - quantity / shares
  - price / avg price
  - fees, if present
- If fees are missing, estimate fees automatically.
- Importing one new day or a full new period must trigger a full recalculation of all analytics.

### 2. PnL and fees
- Compute:
  - daily PnL without fees
  - daily fees
  - daily PnL with fees
- Compute:
  - weekly totals
  - monthly totals
  - total trades
  - green days / red days
  - average PnL per trade
  - average PnL per share

### 3. Calendar
- Monthly calendar must remain in TraderVue-style layout.
- Show for each day:
  - day number
  - daily PnL
  - number of trades
  - avg/share
- Show weekly total in the rightmost column.
- Show monthly PnL at the top.
- Allow clearing a specific day from calculations.
- Allow resetting cleared days.

### 4. Day Review
- Day Review must include a day timeline / selector.
- Selecting a day must update the whole Day Review so it refers only to that selected day.
- The selected day review must include:
  - what went well
  - what went wrong
  - improvement plan
- “Best improvement opportunity” must refer only to the selected day.

### 5. Behavior Score
- Behavior Score must be based on the selected day, not the whole month.
- Include at least:
  - discipline
  - risk control
  - setup quality
- Progress bars must use a color gradient:
  - red for low scores
  - yellow for medium scores
  - green for high scores
- 100% should render fully green.

### 6. Best Hours
- Analyze performance by hour.
- Show:
  - PnL by hour
  - trades by hour
  - shares by hour
  - average gain per share by hour
- In Trader Profile and hour-related interpretation, refer to hours as market-hour periods, while still keeping real clock time visible in 24h format.

### 7. Position Size
- Analyze performance by position-size buckets.
- Show for each bucket:
  - trades
  - shares
  - PnL
  - average gain per share

### 8. Fees Calculator
Add a calculator inside the Position Size tab with:
- input: number of shares
- input: sell price
- option: sell percentage
  - 100%
  - 50%
  - 25%

It must compute:
- cost each way
- round-trip cost
- minimum profit per share required to break even
- net PnL if the selected percentage is sold

### 9. Trader Profile
- Summarize the trader profile based on current imported data.
- Refer to time windows in market-hour format.
- Use 24h format when showing real clock times.
- Highlight:
  - strengths
  - weaknesses
  - emotional tendencies
  - improvement focus

### 10. Setup Review
- Add a legend for ratings:
  - A
  - B
  - C
- Aggregate setup review by ticker.
- Show overall PnL per ticker.
- Each ticker row should support expansion / dropdown.
- Expanded view should show:
  - setups used
  - strategies used
  - emotions observed
  - overall ticker analysis

## Engineering constraints
- Prefer incremental patches over rewrites.
- Preserve current dark UI and visual style.
- Keep code readable and modular.
- Avoid crashes when broker data is incomplete.
- Use safe defaults and defensive parsing.
