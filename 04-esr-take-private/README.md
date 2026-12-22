# ESR Group (HKEX: 1821): take-private LBO model and IC memo

**[Open the model in the browser](https://sanchitkamat.github.io/finance-portfolio/04-esr-take-private/)** (every tab, click any number to see its formula) · **[Download the .xlsx](ESR_1821_TakePrivate_LBO.xlsx?raw=1)** · **[Download the IC memo (.docx)](ESR_IC_Memo.docx?raw=1)**

In 2025 a consortium of Starwood, SSW Partners, Sixth Street, Warburg Pincus and QIA took ESR private at HK$13.00 per share, about US$7.1bn of equity. This project rebuilds the deal from the public filings and asks whether the buyers will make money.

## Result
| | Downside | Base | Upside |
|---|---|---|---|
| Consortium MOIC | 0.00x | 0.81x | 1.89x |
| Consortium IRR | loss of capital | (4.6%) | 15.1% |
| Net debt / FM EBITDA, FY29 | 43.1x | 16.4x | 5.7x |
| Break-even exit multiple | 51.3x | 23.0x | 10.5x |

Entry enterprise value is US$13,460m. That is 48.5x FY24 fund management EBITDA, but it includes about US$7.4bn of property investments. Take those out and the fee business was priced at 21.8x, against a 19.2x median for listed peers.

Recommendation: do not invest new money at HK$13.00.

## Where the base case loses value (US$m)
| Entry equity | Growth in fee EBITDA | Lower exit multiple | Investments sold or marked down | Net debt repaid | Exit equity |
|---|---|---|---|---|---|
| 5,797 | +419 | (660) | (2,539) | +1,669 | 4,686 |

## Tabs
01_Cover, 02_Assumptions (case switch, HKD peg toggle), 03_Hist_FS (FY22-24), 04_SOTP, 05_Sources_Uses, 06_Operating_Model (FY25-29), 07_Debt_Cash_Sweep, 08_Returns_Sensitivities (three data tables), 09_Rule210_Arbitrage (Takeovers Code vote tests, arbitrage spread), 10_Checks.

Colour code: blue = typed-in input, black = formula, green = link from another tab, yellow = not in the filings, my assumption.

## Checks
922 live formulas, 0 errors, 21 of 21 checks OK, no hardcoded outputs.

## Sources
HKEXnews filings for ESR (1821): Rule 3.7 announcement (13 May 2024), Joint Announcement (4 Dec 2024), Scheme Document (21 May 2025), FY2024 results and Annual Report, Court Meeting and effective-date announcements. Every input carries a page citation.

## Files
- `ESR_1821_TakePrivate_LBO.xlsx`: the model
- `ESR_IC_Memo.docx`: five-page investment committee memo
- `charts/`: the three memo charts
- `index.html`: browser view of every tab with formulas
- `scripts/`: builds the model, charts and memo (`bash scripts/run_all.sh`)

Student research, not investment advice.
