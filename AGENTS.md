# AGENTS.md

## Project rules
- Preserve the existing dashboard layout and dark theme.
- Do not rewrite the app unless necessary.
- Prefer small, reviewable changes.
- Keep TypeScript strict and readable.
- Keep calendar layout in TraderVue style.
- All new logic must be derived from imported trade files.
- Avoid fake placeholder analytics when real computed analytics can be used.
- When uncertain, ask for clarification in code comments/TODOs rather than inventing behavior.

## UI rules
- Day Review must always be tied to the selected day.
- Behavior score bars must use red/yellow/green gradient.
- Trader Profile must refer to market-hour periods, plus 24h local labels where useful.
- Setup Review must aggregate by ticker and support expansion.

## Data rules
- Support xlsx/xls/csv/txt import.
- Recompute all metrics after every import.
- Never crash on missing fees; default to estimated fees when needed.