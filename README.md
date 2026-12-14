# Intelligent Document Processing in US Federal Agencies: A Content Analysis of the 2025 AI Use Case Inventory

Data, coding and analysis for a quantitative content analysis of IDP use cases in the OMB 2025 federal AI use case inventory.

- `inputs/` OMB inventory and the screened row lists
- `coding/` primary coder export and tier rubric
- `results/` workbook and hypothesis results; `figures/` and `tables/` below it
- `scripts/` build_idp_analysis.py rebuilds the workbook, verify.py checks the counts
- `tool/` coding tool and its rubric

Source: `inputs/source/2025_individually_reported_AI_use_cases.xlsx` and `inventory.csv` (the same data as CSV) are unchanged from [ombegov/2025-Federal-Agency-AI-Use-Case-Inventory](https://github.com/ombegov/2025-Federal-Agency-AI-Use-Case-Inventory/tree/06c7ebeef5b376524211042bd9673b2a7fefd3e3/Data), commit 06c7ebe. The other files in `inputs/` are the keyword screen, its summary, the duplicate decisions and the final 130-row list.

![OMB Data folder at commit 06c7ebe](inputs/source/omb_data_source.png)

The OMB file has one sheet, `Consolidated Inventory`: a header in row 2 and 3,611 use cases (rows 3 to 3613) across 36 columns. `inventory.csv` holds the same data with short column names.

<img src="inputs/source/omb_excel.png" width="800" alt="OMB inventory xlsx">

| Columns | Content |
|---|---|
| A–F | Agency, agency name, use case ID, use case name, bureau, contact email |
| G–L | Withheld flag, stage of development, high-impact flag and justification, topic area, AI classification |
| M–O | Problem solved, expected benefits, system outputs |
| P–T | Operational date, vendor or in-house, vendor name, ATO, system name |
| U–AA | Training data, data catalog link, PII, PIA link, demographic features, custom code, code link |
| AB–AJ | High-impact practices: testing, impact assessment, potential impacts, independent review, monitoring, operator training, fail-safe, appeal process, public consultation |

The coding reads four of them: `use_case_name` (D), `problem_solved` (M), `system_outputs` (O) and `HI_justification` (J).

Reproduce: `python3 scripts/verify.py` and `python3 scripts/build_idp_analysis.py` (needs pandas and openpyxl). Build outputs are written to `results/_build_*`.

To code, open `tool/coding-tool.html` in a browser. It runs offline; the data and rubric are embedded.

<table>
<tr><td align="center"><a href="tool/screenshots/screening.png"><img src="tool/screenshots/screening.png" width="400" alt="Screening"></a><br>Screening</td><td align="center"><a href="tool/screenshots/tier.png"><img src="tool/screenshots/tier.png" width="400" alt="Tier"></a><br>Tier</td></tr>
</table>
