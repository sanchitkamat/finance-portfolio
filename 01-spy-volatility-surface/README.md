# SPY implied volatility surface

**[Open the live dashboard](https://sanchitkamat.github.io/finance-portfolio/01-spy-volatility-surface/)**

A rotatable 3D picture of implied volatility for SPY options: how expensive "market insurance" is at each strike (x-axis) and expiry (y-axis). Includes the volatility smile, the at-the-money term structure, a data table and a method section.

## Data
- Source: Massive (formerly Polygon) delayed SPY option values, snapshot at the close on Fri 18 Dec 2026, spot $727.39.
- Observed: at-the-money IV for 20 expiries, plus 24 out-of-the-money strikes ($716 to $739) for the 15 Jan 2027 expiry.
- Modelled: points further from spot extend the measured skew slope, flattened for longer dates with a square-root-of-time rule. Every modelled point is labelled as such on the page.

## Findings
1. Crash protection is expensive: 30-day IV is about 26% at 10% below spot vs 14.7% at the money (+11.5 points, modelled).
2. Volatility rises with time: at-the-money IV goes from 11.4% (9 days) to 18.2% (180 days).
3. The market is calm: 14.7% 30-day IV implies a typical daily move of about 0.9%.

