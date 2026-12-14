# Intelligent Document Processing in US Federal Agencies: A Content Analysis of the 2025 AI Use Case Inventory

Data, coding and analysis for a quantitative content analysis of IDP use cases in the OMB 2025 federal AI use case inventory.

- `inputs/` OMB inventory and the screened row lists
- `coding/` primary coder export and tier rubric
- `results/` workbook and hypothesis results; `figures/` and `tables/` below it
- `scripts/` build_idp_analysis.py rebuilds the workbook, verify.py checks the counts
- `tool/` coding tool and its rubric

Source: `inputs/source/2025_individually_reported_AI_use_cases.xlsx` and `inventory.csv` (the same data as CSV) are unchanged from [ombegov/2025-Federal-Agency-AI-Use-Case-Inventory](https://github.com/ombegov/2025-Federal-Agency-AI-Use-Case-Inventory/tree/06c7ebeef5b376524211042bd9673b2a7fefd3e3/Data), commit 06c7ebe. The other files in `inputs/` are the keyword screen, its summary, the duplicate decisions and the final 130-row list.

Reproduce: `python3 scripts/verify.py` and `python3 scripts/build_idp_analysis.py` (needs pandas and openpyxl). Build outputs are written to `results/_build_*`.

To code, open `tool/coding-tool.html` in a browser. It runs offline; the data and rubric are embedded.
