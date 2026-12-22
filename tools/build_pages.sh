#!/usr/bin/env bash
# Rebuild the browser views of the two workbooks. Run from the repository root.
set -euo pipefail
python3 tools/xlsx_to_html.py 03-chipotle-dcf/CMG_DCF_Model.xlsx 03-chipotle-dcf/index.html \
  "Chipotle (CMG): three-statement model and DCF" \
  '<p class="lede">Worth about $32 a share on a perpetuity method and $43 at a 15x exit multiple, against a $35.73 price. The price already assumes 4.2% growth forever.</p><p class="meta">Historicals from SEC filings, FY2023 to FY2025. Forecast 2026E to 2035E. Market data at the 18 December 2026 close. Start with the Walkthrough tab.</p>' \
  CMG_DCF_Model.xlsx
python3 tools/xlsx_to_html.py 04-esr-take-private/ESR_1821_TakePrivate_LBO.xlsx 04-esr-take-private/index.html \
  "ESR Group (1821): take-private LBO" \
  '<p class="lede">At HK$13.00 a share the buyers get back 0.81x their money in the base case. The fee business was priced at 21.8x EBITDA and listed peers trade at a median of 19.2x.</p><p class="meta">Built from HKEXnews filings, with a page reference beside each input. <a href="ESR_IC_Memo.docx" download>Download the investment committee memo</a>.</p>' \
  ESR_1821_TakePrivate_LBO.xlsx
