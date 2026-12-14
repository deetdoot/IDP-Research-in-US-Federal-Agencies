# Intelligent Document Processing in US Federal Agencies: A Content Analysis of the 2025 AI Use Case Inventory

Data, coding and analysis for a quantitative content analysis of IDP use cases in the OMB 2025 federal AI use case inventory.

- `coding/` primary coder export and tier rubric
- `results/` workbook and hypothesis results; `figures/` and `tables/` below it
- `scripts/` build_idp_analysis.py rebuilds the workbook, verify.py checks the counts
- `tool/` coding tool and its rubric

The scripts need the `source/` and `filter/` inputs from the federal-idp-coding folder: `IDP_SRC=/path/to/federal-idp-coding python3 scripts/verify.py`. Build outputs are written to `results/_build_*`.

To code, open `tool/coding-tool.html` in a browser. It runs offline; the data and rubric are embedded.
