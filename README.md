# Annual Report AI Mention Extractor

Finds sentences that mention AI in company annual reports. Saves them to Excel with page numbers so each one can be checked. Built for my dissertation.

It uses keyword matching. No AI judges the text.

## How to run it

1. Install: `pip install pymupdf openpyxl`
2. Put PDF reports in a folder called `reports`. Name them like `Aviva_2025.pdf`.
3. Run: `python ai_report_analyser.py`

Results are saved in `output/AI_Analysis_Output.xlsx`.
