# Chipotle (CMG): 3-statement model and DCF

**[Open the model in the browser](https://sanchitkamat.github.io/finance-portfolio/03-chipotle-dcf/)** (every tab, click any number to see its formula) · **[Download CMG_DCF_Model.xlsx](CMG_DCF_Model.xlsx?raw=1)**

A linked income statement, balance sheet and cash flow statement for Chipotle, forecast 2026E to 2035E, feeding a discounted cash flow valuation.

## Result
| | |
|---|---|
| Value per share, perpetuity growth method | $32.01 |
| Value per share, 15x exit multiple | $43.31 |
| Share price, 18 Dec 2026 close | $35.73 |
| Upside / (downside), perpetuity method | (10.4%) |
| Enterprise value | $39.8bn |
| WACC | 8.87% |
| Terminal growth | 3.0% |

## Tabs
Cover → Walkthrough (every step explained, with a worked 2027 example) → Source_Data (10-K / 10-Q figures) → Drivers (assumptions) → Income_Statement → Balance_Sheet → Cash_Flow → WACC → DCF.

Colour code: blue = typed-in input, black = formula, green = link from another tab.

## Sources
- Chipotle 10-K for FY2025 and FY2024, 10-Q for Q3 2026 (SEC EDGAR)
- Share price $35.73 and beta 0.92 (StockAnalysis), 10-year Treasury 4.98% (18 Dec 2026), equity risk premium 4.23% (Damodaran, January 2026)

## Files
- `CMG_DCF_Model.xlsx`: the model (open in Excel)
- `index.html`: browser view of every tab with formulas
- `build_model.py`: Python script that writes the workbook
