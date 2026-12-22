# SPY implied volatility surface

**[Open the dashboard](https://sanchitkamat.github.io/finance-portfolio/01-spy-volatility-surface/)**

A 3D view of implied volatility for SPY options by strike and expiry, with the smile, the at-the-money term structure, the method and the full data table.

## What it shows
1. Protection against a fall is expensive. With 27 days to go, volatility is about 26% at 10% below the market and 14.7% at the money, a gap of 11.5 points (modelled).
2. Volatility rises with time, from 11.4% at 9 days to 18.2% at 180 days (observed).
3. The market was fairly calm. 14.7% a year works out to a typical daily move of about 0.93%. The VIX closed at 17.39, below its 19.4 average since 1990, three days after closing at 25.40.

## Data
- Option values: Massive (formerly Polygon), delayed, 18 December 2026 close, SPY at $727.39.
- VIX: Cboe daily history.
- Observed: at-the-money volatility for 20 expiries, plus 24 strikes ($716 to $739) for the 15 January 2027 expiry.
- Modelled: everything further from the current price. It extends the observed slope and flattens it for longer dates with a square-root-of-time rule. The page marks modelled and observed points in different colours.

## Checks
The grid has no calendar arbitrage and no butterfly arbitrage across all 20 expiries.
