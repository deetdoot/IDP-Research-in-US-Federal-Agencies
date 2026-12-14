"""Build the analysis workbook for the IDP content analysis.

Inputs:  coding/ (coding export, rubric), results/tables/ (coded rows) and
         inputs/ (OMB inventory.csv, keyword-screen summary, duplicate decisions).
Outputs: results/_build_IDP_analysis_v1.0.xlsx (the workbook) and
         results/_build_py_values.json (the Python-side numbers, for checking).
Run:     python3 scripts/build_idp_analysis.py
"""

import json
import math
import os
import re
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
REPO_DIR = Path(__file__).resolve().parents[1]
INPUTS_DIR = REPO_DIR / "inputs"
CODING_DIR = REPO_DIR / "coding"
RESULTS_DIR = REPO_DIR / "results"
TABLES_DIR = RESULTS_DIR / "tables"

CODING_EXPORT_JSON = CODING_DIR / "coding_eae_v1.0_2026-12-13.json"
RUBRIC_MD = CODING_DIR / "rubric_v1.0.md"
CODED_ROWS_CSV = TABLES_DIR / "included_coded.csv"
MERGED_USE_CASES_CSV = TABLES_DIR / "included_coded_v2_merged.csv"

OUTPUT_XLSX = RESULTS_DIR / "_build_IDP_analysis_v1.0.xlsx"
OUTPUT_VALUES_JSON = RESULTS_DIR / "_build_py_values.json"

# Relative to the inputs folder (see get_source_dir).
INVENTORY_CSV = "source/inventory.csv"
KEYWORD_SUMMARY_JSON = "source/Filtered Tools - inventory.summary.json"
DUPLICATE_DECISIONS_CSV = "filter/duplicate_decisions.csv"

# ---------------------------------------------------------------------------
# Data values
# ---------------------------------------------------------------------------
DEPLOYED = "Deployed"
PILOT = "Pilot"
RETIRED = "Retired"
PRE_DEPLOYMENT = "Pre-deployment"
BLANK_STAGE = ""

TIERS = ["T1", "T2", "T3", "T4", "T5"]
TIER_LABELS = {
    "T1": "Pure Capture",
    "T2": "Semantic Classification",
    "T3": "Evidence Grounding",
    "T4": "Decision Support",
    "T5": "Autonomous Decision",
}
HIGHER_TIERS = ["T3", "T4", "T5"]

# The 7 CDEROne rows are one system; they are merged into the row below.
CDER_SYSTEM_NAME = "CDEROne"
CDER_KEPT_ROW = 1986

SOURCING_GROUPS = [
    ("Vendor Purchased", "Vendor Purchased"),
    ("In-house Development", "In-house Development"),
    ("Mixed (contracting and in-house)", "Contracting and In House"),
]

# ---------------------------------------------------------------------------
# Statistics
# ---------------------------------------------------------------------------
ALPHA = 0.05  # significance level and 95% intervals
H1_NULL_SHARE = 0.5  # H1: T1 and the next tier equally likely
T5_MAX_SHARE = 0.05  # H2: T5 share is below 5%
FUNNEL_TAIL_95 = 0.025  # each side of a 95% funnel limit
FUNNEL_TAIL_998 = 0.001  # each side of a 99.8% funnel limit
BISECTION_STEPS = 200

# ---------------------------------------------------------------------------
# Expected counts (the build stops if the data disagree)
# ---------------------------------------------------------------------------
EXPECTED_USE_CASES = 74
EXPECTED_DEPLOYED_IDP = 50
EXPECTED_PILOT_IDP = 24
EXPECTED_SCREENED_ROWS = 130
EXPECTED_INCLUDED_ROWS = 80
EXPECTED_DUPLICATE_ROWS = [1240, 1989, 2007]
EXPECTED_MERGED_AWAY = 6
EXPECTED_DEPLOYED_BASE = 1031
EXPECTED_AGENCIES = 31

# Workbook layout
CODED_SHEET_LAST_ROW = EXPECTED_USE_CASES + 1  # header row plus one row per use case
CODED_COLUMNS = [
    "source_row",
    "id",
    "agency",
    "agency_name",
    "use_case_name",
    "development_stage",
    "contracting_usage",
    "problem_solved",
    "system_outputs",
    "HI_justification",
    "tier",
]

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
TITLE_FONT = Font(bold=True, size=14, name="Calibri")
HEADING_FONT = Font(bold=True, size=12, color="1F3864")
BOLD_FONT = Font(bold=True, name="Calibri")
TOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
PYTHON_CHECK_FILL = PatternFill("solid", fgColor="F2F2F2")  # grey: values from Python
THIN_SIDE = Side(style="thin", color="BFBFBF")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


# ---------------------------------------------------------------------------
# Load
# ---------------------------------------------------------------------------
def get_source_dir():
    """inputs/ in this repo, or another folder with the same layout if IDP_SRC is set."""
    return os.environ.get("IDP_SRC", str(INPUTS_DIR))


def load_inputs(source_dir):
    inventory = pd.read_csv(
        os.path.join(source_dir, INVENTORY_CSV), keep_default_na=False, dtype=str
    )
    # source_row is the 1-based data row number in the inventory
    inventory["source_row"] = range(1, len(inventory) + 1)

    with open(os.path.join(source_dir, KEYWORD_SUMMARY_JSON)) as f:
        keyword_summary = json.load(f)
    with open(CODING_EXPORT_JSON) as f:
        coding_export = json.load(f)

    return {
        "inventory": inventory,
        "duplicates": pd.read_csv(os.path.join(source_dir, DUPLICATE_DECISIONS_CSV)),
        "records": pd.DataFrame(coding_export["records"]),
        "coded_rows": pd.read_csv(CODED_ROWS_CSV),
        "use_cases": pd.read_csv(MERGED_USE_CASES_CSV),
        "keyword_summary": keyword_summary,
    }


# ---------------------------------------------------------------------------
# Filter
# ---------------------------------------------------------------------------
def keyword_screen_counts(keyword_summary):
    for step in keyword_summary["steps"]:
        if step["type"] == "keywords":
            return step["counts"]
    raise ValueError("no keyword step in the screen summary")


def duplicate_rows_dropped(duplicates):
    dropped_a = duplicates.source_row_a[duplicates.decision == "drop_a"]
    dropped_b = duplicates.source_row_b[duplicates.decision == "drop_b"]
    return sorted(set(dropped_a) | set(dropped_b))


def cder_rows_merged_away(coded_rows):
    system_names = coded_rows.system_name_ato.fillna("")
    cder_rows = coded_rows[system_names.str.contains(CDER_SYSTEM_NAME)]
    return sorted(set(cder_rows.source_row) - {CDER_KEPT_ROW})


# ---------------------------------------------------------------------------
# Count
# ---------------------------------------------------------------------------
def tier_counts_by_stage(use_cases):
    table = use_cases.groupby(["development_stage", "tier"]).size()
    table = table.unstack(fill_value=0).reindex(columns=TIERS, fill_value=0)

    deployed = {tier: int(table.loc[DEPLOYED, tier]) for tier in TIERS}
    pilot = {tier: int(table.loc[PILOT, tier]) for tier in TIERS}
    pooled = {tier: deployed[tier] + pilot[tier] for tier in TIERS}
    return deployed, pilot, pooled


def agency_prevalence_table(inventory, use_cases, merged_away, dropped):
    """One row per agency: raw Deployed rows, rows removed, base and IDP count."""
    by_row = inventory.set_index("source_row")
    deployed_rows = inventory[inventory.development_stage == DEPLOYED]
    deployed_idp = use_cases[use_cases.development_stage == DEPLOYED]

    raw = deployed_rows.groupby("agency_name").size()
    merged = by_row.loc[merged_away].groupby("agency_name").size()
    duplicate = by_row.loc[dropped].groupby("agency_name").size()
    idp = deployed_idp.groupby("agency_name").size()

    table = pd.DataFrame({"raw": raw})
    table["merged"] = merged.reindex(table.index).fillna(0).astype(int)
    table["dropped"] = duplicate.reindex(table.index).fillna(0).astype(int)
    table["base"] = table.raw - table.merged - table.dropped
    table["idp"] = idp.reindex(table.index).fillna(0).astype(int)

    table = table.reset_index().sort_values(
        ["idp", "base", "agency_name"], ascending=[False, False, True]
    )
    return table.reset_index(drop=True)


# ---------------------------------------------------------------------------
# Test
# ---------------------------------------------------------------------------
def binom_pmf(k, n, p):
    """P(X = k) for X ~ Binomial(n, p)."""
    return math.comb(n, k) * p**k * (1 - p) ** (n - k)


def binom_cdf(k, n, p):
    """P(X <= k)."""
    if k < 0:
        return 0.0
    return sum(binom_pmf(i, n, p) for i in range(0, k + 1))


def binom_sf(k, n, p):
    """P(X >= k)."""
    if k <= 0:
        return 1.0
    return 1 - binom_cdf(k - 1, n, p)


def bisect_root(func, low=0.0, high=1.0):
    """Root of an increasing function on [low, high] by bisection."""
    for _ in range(BISECTION_STEPS):
        mid = (low + high) / 2
        if func(mid) > 0:
            high = mid
        else:
            low = mid
    return (low + high) / 2


def clopper_pearson(k, n, alpha=ALPHA):
    """Exact two-sided confidence interval for a binomial share k/n."""

    def upper_tail_excess(p):
        return sum(binom_pmf(i, n, p) for i in range(k, n + 1)) - alpha / 2

    def lower_tail_shortfall(p):
        return alpha / 2 - binom_cdf(k, n, p)

    lower = 0.0 if k == 0 else bisect_root(upper_tail_excess)
    upper = 1.0 if k == n else bisect_root(lower_tail_shortfall)
    return lower, upper


def test_hypotheses(tier_counts):
    """H1 (T1 is the most common tier) and H2 (T5 share below 5%).

    Both tests are one-sided because each hypothesis has a direction.
    H1 compares T1 with the next-largest tier only: if T1 beats that tier it
    beats all the others.
    """
    n = int(sum(tier_counts.values()))
    t1_count = tier_counts["T1"]
    next_tier = max(TIERS[1:], key=lambda tier: tier_counts[tier])
    next_count = tier_counts[next_tier]
    t1_low, t1_high = clopper_pearson(t1_count, n)
    t5_count = tier_counts["T5"]

    # Keys are short because they are also the keys in _build_py_values.json.
    return dict(
        n=n,
        k=t1_count,
        share=t1_count / n,
        lo=t1_low,
        hi=t1_high,
        nxt=next_tier,
        k2=next_count,
        n1=t1_count + next_count,
        p1=binom_sf(t1_count, t1_count + next_count, H1_NULL_SHARE),
        t5=t5_count,
        t5share=t5_count / n,
        p2=binom_cdf(t5_count, n, T5_MAX_SHARE),
        # with 0 observed, the one-sided 95% upper bound solves (1 - p)^n = alpha
        ub=1 - ALPHA ** (1 / n),
    )


def funnel_limits(n, p0, tail):
    """Lower and upper funnel limits, as shares, for an agency with base n.

    Exact binomial limits are whole counts, so each limit is placed between
    the two counts on either side of it by linear interpolation; this gives
    the smooth funnel lines.
    """
    # upper: first count whose upper tail P(X >= r) is at most the tail size
    first_above = next(r for r in range(0, n + 2) if binom_sf(r, n, p0) <= tail)
    if 1 <= first_above <= n:
        r = first_above - 1
        upper = r + (binom_sf(r, n, p0) - tail) / binom_pmf(r, n, p0)
    else:
        upper = float(n)

    # lower: last count whose lower tail P(X <= s) is at most the tail size
    below = [s for s in range(0, n + 1) if binom_cdf(s, n, p0) <= tail]
    if below:
        s = max(below)
        lower = s + (tail - binom_cdf(s, n, p0)) / binom_pmf(s + 1, n, p0)
    else:
        lower = 0.0

    return lower / n, upper / n


def funnel_flag(upper_tail, lower_tail, tail, label):
    if upper_tail <= tail:
        return "Above %s limit" % label
    if lower_tail <= tail:
        return "Below %s limit" % label
    return "Within"


def funnel_analysis(agencies, p0):
    rows = []
    for agency in agencies.itertuples():
        k = int(agency.idp)
        n = int(agency.base)
        upper_tail = binom_sf(k, n, p0)
        lower_tail = binom_cdf(k, n, p0)
        rows.append(
            dict(
                agency=agency.agency_name,
                k=k,
                n=n,
                u=upper_tail,
                l=lower_tail,
                f95=funnel_flag(upper_tail, lower_tail, FUNNEL_TAIL_95, "95%"),
                f998=funnel_flag(upper_tail, lower_tail, FUNNEL_TAIL_998, "99.8%"),
                l95=funnel_limits(n, p0, FUNNEL_TAIL_95),
                l998=funnel_limits(n, p0, FUNNEL_TAIL_998),
            )
        )
    return rows


# ---------------------------------------------------------------------------
# Write: helpers
# ---------------------------------------------------------------------------
def write_header(ws, row, labels, start_column=1):
    for offset, label in enumerate(labels):
        cell = ws.cell(row=row, column=start_column + offset, value=label)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        cell.border = CELL_BORDER


def set_widths(ws, widths):
    for column, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(column)].width = width


def draw_borders(ws, first_row, last_row, first_column, last_column):
    for row in range(first_row, last_row + 1):
        for column in range(first_column, last_column + 1):
            ws.cell(row=row, column=column).border = CELL_BORDER


def style_total_row(ws, row, first_column, last_column):
    for column in range(first_column, last_column + 1):
        cell = ws.cell(row=row, column=column)
        cell.fill = TOTAL_FILL
        cell.font = BOLD_FONT


def python_check_cell(ws, row, column, value, number_format=None):
    cell = ws.cell(row=row, column=column, value=value)
    cell.fill = PYTHON_CHECK_FILL
    if number_format:
        cell.number_format = number_format
    return cell


def coded_column(name):
    """Column letter of a field in the Coded_Use_Cases sheet."""
    return get_column_letter(CODED_COLUMNS.index(name) + 1)


def coded_range(name, absolute=True):
    """Cell range of one Coded_Use_Cases column, e.g. Coded_Use_Cases!$F$2:$F$75."""
    column = coded_column(name)
    if absolute:
        return "Coded_Use_Cases!$%s$2:$%s$%d" % (column, column, CODED_SHEET_LAST_ROW)
    return "Coded_Use_Cases!%s2:%s%d" % (column, column, CODED_SHEET_LAST_ROW)


# ---------------------------------------------------------------------------
# Write: sheets
# ---------------------------------------------------------------------------
README_TITLE = (
    "Intelligent Document Processing in US Federal Agencies: "
    "analysis of the OMB 2025 AI Use Case Inventory"
)
README_SUBTITLE = "Analysis workbook v1.0. Date: 2026-12-14. Rubric: v1.0. Coder: eae."
TIER_SECTION = (
    "Tier definitions (rubric v1.0; coded from use_case_name, problem_solved, "
    "system_outputs and HI_justification)"
)

# README sheet text: (heading, paragraphs). The tier section is filled from the rubric.
README_SECTIONS = [
    (
        "Data sources",
        [
            "inventory.csv: OMB 2025 individually reported AI use cases (3,611 rows); github.com/ombegov/2025-Federal-Agency-AI-Use-Case-Inventory, commit 06c7ebeef5b376524211042bd9673b2a7fefd3e3; sha256 a62721202ca4b110ce3c53ffdb688d05ad27a35971a7afda4f1179b2493e31d0",
            "Filtered Tools - inventory.csv: 133 rows retained by the stage and keyword screen (filter/keywords.json)",
            "filter/duplicate_decisions.csv: duplicate decisions (3 rows dropped); Final Filtered List of AI tools.csv: 130 rows (sha256 cd4e2991ba98d3184f77ebdd212f91a8c049736e3fa8b061ec83527e21d55907)",
            "coding_eae_v1.0_2026-12-13.json: coding export, 130 records (80 include, 45 exclude, 5 unsure); included_coded.csv: the 80 included rows with tiers",
            "included_coded_v2_merged.csv: 74 use cases after merging the 7 CDEROne rows into one (sheet Coded_Use_Cases)",
        ],
    ),
    (
        "Unit of analysis and scope rules",
        [
            "The unit is the use case. Rows with development stage Pre-deployment, Retired or blank are excluded; Deployed and Pilot rows are analysed, Deployed is the primary scope.",
            'The 7 FDA/CDER rows that share the authorized system "CDEROne Analytics: FISMA-high environment" are merged into one Deployed row at T3 (the highest of the 7 row tiers).',
            "DOJ source_row 1240, HHS 1989 and HHS 2007 are dropped as duplicates (filter/duplicate_decisions.csv).",
            "Prevalence denominator = raw Deployed rows minus rows merged away (6) minus rows dropped as duplicates (3): 1,040 - 6 - 3 = 1,031 (HHS 167 - 8 = 159; DOJ 163 - 1 = 162).",
            "Duplicates among non-IDP rows in the base are not identified. 18 deployed IDP rows have no usable system name.",
            "The 5 rows the coder marked unsure are not coded and are not in the analysis.",
        ],
    ),
    (TIER_SECTION, []),
    (
        "Test methods",
        [
            "H1: T1 (Pure Capture) is the most common tier. One-sided exact binomial test of T1 against the next-largest tier, H0: p = 0.5 on the T1 + next-tier count; p = 1 - BINOM.DIST(k-1, n, 0.5, TRUE). 95% CI for the T1 share: Clopper-Pearson, BETA.INV(0.025, k, n-k+1) to BETA.INV(0.975, k+1, n-k).",
            "H2: T5 share is below 5%. Exact binomial p = P(X <= observed T5 count | n, 0.05); one-sided 95% upper bound = 1 - 0.05^(1/n) (valid for a T5 count of 0).",
            "Pooled (Deployed + Pilot) is the primary analysis; Deployed only is reported alongside it.",
            "Funnel: each agency deployed IDP share compared with the overall share p0 = 50/1,031 using the exact binomial. An agency is flagged above (below) a limit when P(X >= k) (P(X <= k)) is at most 0.025 for the 95% limit or 0.001 for the 99.8% limit. Plotted limits are linear interpolations of the exact binomial limits.",
            "T3+ share (Sourcing sheet) = share of rows coded T3, T4 or T5.",
        ],
    ),
    (
        "Sheets",
        [
            "Sample_Flow; Coded_Use_Cases; Tier_Counts (COUNTIFS on Coded_Use_Cases); Prevalence; Agency_Tier; Hypothesis_Tests (live formulas with a Python check column); Funnel; Sourcing.",
            "Cells shaded grey hold values computed independently in Python for comparison with the live formulas.",
        ],
    ),
]


def readme_lines(tier_definitions):
    """(style, text) for each README row: a blank row, then heading and paragraphs."""
    lines = [("title", README_TITLE), ("", README_SUBTITLE)]
    for heading, paragraphs in README_SECTIONS:
        if heading == TIER_SECTION:
            paragraphs = [
                tier + " " + label + ": " + definition
                for tier, label, definition in tier_definitions
            ]
        lines.append(("", ""))
        lines.append(("h", heading))
        for paragraph in paragraphs:
            lines.append(("", paragraph))
    return lines


def read_tier_definitions():
    with open(RUBRIC_MD, encoding="utf-8") as f:
        rubric = f.read()
    pattern = r"### (T\d) ([^\n]+)\n\*\*Definition:\*\* ([^\n]+)"
    definitions = [match.groups() for match in re.finditer(pattern, rubric)]
    assert len(definitions) == len(TIERS)
    return definitions


def write_readme_sheet(wb, tier_definitions):
    ws = wb.active
    ws.title = "README"

    for row, (kind, text) in enumerate(readme_lines(tier_definitions), 1):
        cell = ws.cell(row=row, column=1, value=text)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if kind == "title":
            cell.font = TITLE_FONT
        if kind == "h":
            cell.font = HEADING_FONT

    ws.column_dimensions["A"].width = 150
    ws.freeze_panes = "A2"


def flow_row(step):
    """Sheet row of a Sample_Flow step (step 1 is on row 2)."""
    return step + 1


def write_sample_flow_sheet(wb, data, keyword_counts, dropped, merged_away):
    ws = wb.create_sheet("Sample_Flow")
    inventory = data["inventory"]
    records = data["records"]
    stage_counts = inventory.development_stage.value_counts()
    retained = "Retained: R1 %d, R2 %d, R3 %d" % (
        keyword_counts["R1"],
        keyword_counts["R2"],
        keyword_counts["R3"],
    )

    # Step table. Rows remaining is a formula except for the first step.
    write_header(
        ws, 1, ["Step", "Description", "Rows removed", "Rows remaining", "Note"]
    )
    steps = [
        (
            "1",
            "OMB 2025 inventory, individually reported AI use cases",
            None,
            len(inventory),
            "inventory.csv",
        ),
        (
            "2",
            "Excluded: development_stage = Retired",
            int(stage_counts[RETIRED]),
            None,
            "",
        ),
        (
            "3",
            "Excluded: development_stage = Pre-deployment",
            int(stage_counts[PRE_DEPLOYMENT]),
            None,
            "",
        ),
        (
            "4",
            "Excluded: development_stage blank",
            int(stage_counts[BLANK_STAGE]),
            None,
            "Remaining = Deployed 1,040 + Pilot 440",
        ),
        (
            "5",
            "Keyword screen: no strong or weak term matched",
            keyword_counts["not_matched"],
            None,
            "use_case_name, problem_solved, system_outputs",
        ),
        (
            "6",
            "Keyword screen: weak term only (rule R4a)",
            keyword_counts["R4a"],
            None,
            "",
        ),
        (
            "7",
            "Keyword screen: weak term with an exclusion trigger (rule R4b)",
            keyword_counts["R4b"],
            None,
            retained,
        ),
        (
            "8",
            "Duplicates dropped (DOJ 1240, HHS 1989, HHS 2007)",
            len(dropped),
            None,
            "Final Filtered List of AI tools.csv",
        ),
        (
            "9",
            "Coder decision: exclude",
            int((records.decision == "exclude").sum()),
            None,
            "Screened rows (130) coded in the export",
        ),
        (
            "10",
            "Coder decision: unsure (not coded, not analysed)",
            int((records.decision == "unsure").sum()),
            None,
            "Included rows = 80",
        ),
        (
            "11",
            "CDEROne merge: 7 rows into 1",
            len(merged_away),
            None,
            "Use cases analysed",
        ),
    ]
    for row, (step, description, removed, remaining, note) in enumerate(steps, 2):
        if remaining is None:
            remaining = "=D%d-C%d" % (row - 1, row)
        ws.cell(row=row, column=1, value=step)
        ws.cell(row=row, column=2, value=description)
        ws.cell(row=row, column=3, value=removed)
        ws.cell(row=row, column=4, value=remaining)
        ws.cell(row=row, column=5, value=note)

    # Checks against the expected counts
    check_header_row = len(steps) + 3
    write_header(ws, check_header_row, ["", "Check", "Value", "Expected", ""])
    stage_range = coded_range("development_stage", absolute=False)
    checks = [
        (
            "Screened rows after duplicates (step 8)",
            "=D%d" % flow_row(8),
            EXPECTED_SCREENED_ROWS,
        ),
        ("Included rows (step 10)", "=D%d" % flow_row(10), EXPECTED_INCLUDED_ROWS),
        ("Use cases analysed (step 11)", "=D%d" % flow_row(11), EXPECTED_USE_CASES),
        (
            "Deployed use cases in Coded_Use_Cases",
            '=COUNTIF(%s,"Deployed")' % stage_range,
            EXPECTED_DEPLOYED_IDP,
        ),
        (
            "Pilot use cases in Coded_Use_Cases",
            '=COUNTIF(%s,"Pilot")' % stage_range,
            EXPECTED_PILOT_IDP,
        ),
    ]
    for row, (label, formula, expected) in enumerate(checks, check_header_row + 1):
        ws.cell(row=row, column=2, value=label)
        ws.cell(row=row, column=3, value=formula)
        python_check_cell(ws, row, 4, expected)

    # Deployed base: the prevalence denominator
    base_header_row = check_header_row + len(checks) + 3
    write_header(ws, base_header_row, ["", "Deployed base", "Rows", "Expected", ""])
    raw_deployed = int((inventory.development_stage == DEPLOYED).sum())
    base_parts = [
        ("Raw Deployed rows in inventory", raw_deployed),
        ("Less: CDEROne rows merged away", -len(merged_away)),
        ("Less: rows dropped as duplicates", -len(dropped)),
    ]
    first_part_row = base_header_row + 1
    for row, (label, value) in enumerate(base_parts, first_part_row):
        ws.cell(row=row, column=2, value=label)
        ws.cell(row=row, column=3, value=value)

    base_total_row = first_part_row + len(base_parts)
    last_part_row = base_total_row - 1
    ws.cell(row=base_total_row, column=2, value="Deployed base (denominator)")
    ws.cell(
        row=base_total_row,
        column=3,
        value="=SUM(C%d:C%d)" % (first_part_row, last_part_row),
    )
    style_total_row(ws, base_total_row, 2, 3)
    python_check_cell(ws, base_total_row, 4, EXPECTED_DEPLOYED_BASE)

    draw_borders(ws, 1, len(steps) + 1, 1, 5)
    set_widths(ws, [8, 62, 16, 16, 52])
    ws.freeze_panes = "A2"
    for row in range(2, base_total_row + 1):
        for column in (3, 4):
            ws.cell(row=row, column=column).number_format = "#,##0"


def write_coded_use_cases_sheet(wb, use_cases):
    ws = wb.create_sheet("Coded_Use_Cases")
    write_header(ws, 1, CODED_COLUMNS)

    # Deployed first, then Pilot; within each, by agency and row.
    ordered = use_cases.copy()
    ordered["stage_order"] = ordered.development_stage.map({DEPLOYED: 0, PILOT: 1})
    ordered = ordered.sort_values(["stage_order", "agency", "source_row"])

    for row, values in enumerate(ordered[CODED_COLUMNS].itertuples(index=False), 2):
        for column, value in enumerate(values, 1):
            if isinstance(value, float) and math.isnan(value):
                value = None
            if isinstance(value, str):
                value = value.strip()
            cell = ws.cell(row=row, column=column, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=False)

    assert ws.max_row == CODED_SHEET_LAST_ROW
    set_widths(ws, [11, 12, 9, 34, 44, 16, 26, 60, 60, 60, 7])
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = "A1:%s%d" % (coded_column("tier"), CODED_SHEET_LAST_ROW)


def write_tier_counts_sheet(wb, deployed, pilot, pooled):
    ws = wb.create_sheet("Tier_Counts")
    stage_range = coded_range("development_stage")
    tier_range = coded_range("tier")
    first_tier_row = 2
    total_row = first_tier_row + len(TIERS)

    # Live counts from Coded_Use_Cases
    write_header(
        ws,
        1,
        [
            "Tier",
            "Label",
            "Deployed",
            "Pilot",
            "Pooled",
            "Deployed share",
            "Pilot share",
            "Pooled share",
        ],
    )
    for row, tier in enumerate(TIERS, first_tier_row):
        ws.cell(row=row, column=1, value=tier)
        ws.cell(row=row, column=2, value=TIER_LABELS[tier])
        for column, stage in ((3, DEPLOYED), (4, PILOT)):
            formula = '=COUNTIFS(%s,"%s",%s,$A%d)' % (
                stage_range,
                stage,
                tier_range,
                row,
            )
            ws.cell(row=row, column=column, value=formula)
        ws.cell(row=row, column=5, value="=C%d+D%d" % (row, row))
        for share_column, count_letter in ((6, "C"), (7, "D"), (8, "E")):
            formula = "=%s%d/%s$%d" % (count_letter, row, count_letter, total_row)
            ws.cell(row=row, column=share_column, value=formula).number_format = "0.0%"

    ws.cell(row=total_row, column=1, value="Total")
    for column in range(3, 9):
        letter = get_column_letter(column)
        formula = "=SUM(%s%d:%s%d)" % (letter, first_tier_row, letter, total_row - 1)
        cell = ws.cell(row=total_row, column=column, value=formula)
        if column >= 6:
            cell.number_format = "0.0%"
    style_total_row(ws, total_row, 1, 8)
    draw_borders(ws, 1, total_row, 1, 8)

    # The same counts from Python
    check_header_row = total_row + 3
    first_check_row = check_header_row + 1
    check_total_row = first_check_row + len(TIERS)
    ws.cell(row=check_header_row - 1, column=1, value="Python check").font = BOLD_FONT
    write_header(ws, check_header_row, ["Tier", "", "Deployed", "Pilot", "Pooled"])
    for row, tier in enumerate(TIERS, first_check_row):
        ws.cell(row=row, column=1, value=tier)
        for column, counts in ((3, deployed), (4, pilot), (5, pooled)):
            python_check_cell(ws, row, column, int(counts[tier]))
    ws.cell(row=check_total_row, column=1, value="Total")
    for column, counts in ((3, deployed), (4, pilot), (5, pooled)):
        python_check_cell(ws, check_total_row, column, sum(counts.values()))
    draw_borders(ws, check_header_row, check_total_row, 1, 5)

    # OK when every live count, including the total, equals the Python count
    match_row = check_total_row + 2
    row_gap = first_check_row - first_tier_row
    ws.cell(row=match_row, column=1, value="Match")
    for column, letter in ((3, "C"), (4, "D"), (5, "E")):
        pairs = [
            "%s%d=%s%d" % (letter, row, letter, row + row_gap)
            for row in range(first_tier_row, total_row + 1)
        ]
        formula = '=IF(AND(%s),"OK","CHECK")' % ",".join(pairs)
        ws.cell(row=match_row, column=column, value=formula)

    set_widths(ws, [10, 26, 12, 12, 12, 16, 14, 14])
    ws.freeze_panes = "A2"


def write_prevalence_sheet(wb, agencies):
    """Returns the row of the all-agencies total, which the Funnel sheet uses."""
    ws = wb.create_sheet("Prevalence")
    agency_range = coded_range("agency_name")
    stage_range = coded_range("development_stage")
    count_columns = (2, 3, 4, 5, 6, 8, 9)

    write_header(
        ws,
        1,
        [
            "Agency",
            "Raw Deployed rows",
            "Merged away",
            "Dropped as duplicates",
            "Deployed base",
            "Deployed IDP use cases",
            "IDP share of base",
            "Python check: base",
            "Python check: IDP",
        ],
    )
    for row, agency in enumerate(agencies.itertuples(), 2):
        ws.cell(row=row, column=1, value=agency.agency_name)
        ws.cell(row=row, column=2, value=int(agency.raw))
        ws.cell(row=row, column=3, value=int(agency.merged))
        ws.cell(row=row, column=4, value=int(agency.dropped))
        ws.cell(row=row, column=5, value="=B%d-C%d-D%d" % (row, row, row))
        idp_formula = '=COUNTIFS(%s,$A%d,%s,"Deployed")' % (
            agency_range,
            row,
            stage_range,
        )
        ws.cell(row=row, column=6, value=idp_formula)
        ws.cell(row=row, column=7, value="=F%d/E%d" % (row, row)).number_format = "0.0%"
        python_check_cell(ws, row, 8, int(agency.base))
        python_check_cell(ws, row, 9, int(agency.idp))

    last_agency_row = len(agencies) + 1
    total_row = last_agency_row + 1
    ws.cell(row=total_row, column=1, value="All agencies")
    for column in count_columns:
        letter = get_column_letter(column)
        formula = "=SUM(%s2:%s%d)" % (letter, letter, last_agency_row)
        ws.cell(row=total_row, column=column, value=formula)
    share_formula = "=F%d/E%d" % (total_row, total_row)
    ws.cell(row=total_row, column=7, value=share_formula).number_format = "0.0%"
    style_total_row(ws, total_row, 1, 9)
    draw_borders(ws, 1, total_row, 1, 9)

    for row in range(2, total_row + 1):
        for column in count_columns:
            ws.cell(row=row, column=column).number_format = "#,##0"

    note_row = total_row + 2
    ws.cell(
        row=note_row,
        column=1,
        value="Agencies in the base with zero Deployed IDP use cases:",
    )
    ws.cell(row=note_row, column=6, value="=COUNTIF(F2:F%d,0)" % last_agency_row)

    set_widths(ws, [46, 14, 13, 16, 14, 18, 16, 16, 16])
    ws.freeze_panes = "B2"
    return total_row


def write_agency_tier_sheet(wb, agencies):
    ws = wb.create_sheet("Agency_Tier")
    agency_range = coded_range("agency_name")
    stage_range = coded_range("development_stage")
    tier_range = coded_range("tier")
    last_prevalence_row = len(agencies) + 1
    agencies_with_idp = agencies[agencies.idp > 0].reset_index(drop=True)

    write_header(
        ws,
        1,
        ["Agency (Deployed IDP use cases)"] + TIERS + ["Total", "Matches Prevalence"],
    )
    for row, agency in enumerate(agencies_with_idp.itertuples(), 2):
        ws.cell(row=row, column=1, value=agency.agency_name)
        for offset in range(len(TIERS)):
            tier_letter = get_column_letter(2 + offset)
            formula = '=COUNTIFS(%s,$A%d,%s,"Deployed",%s,%s$1)' % (
                agency_range,
                row,
                stage_range,
                tier_range,
                tier_letter,
            )
            ws.cell(row=row, column=2 + offset, value=formula)
        ws.cell(row=row, column=7, value="=SUM(B%d:F%d)" % (row, row))
        lookup = "INDEX(Prevalence!$F$2:$F$%d,MATCH(A%d,Prevalence!$A$2:$A$%d,0))" % (
            last_prevalence_row,
            row,
            last_prevalence_row,
        )
        ws.cell(row=row, column=8, value='=IF(G%d=%s,"OK","CHECK")' % (row, lookup))

    last_row = len(agencies_with_idp) + 1
    total_row = last_row + 1
    ws.cell(row=total_row, column=1, value="Total")
    for column in range(2, 8):
        letter = get_column_letter(column)
        ws.cell(
            row=total_row,
            column=column,
            value="=SUM(%s2:%s%d)" % (letter, letter, last_row),
        )
    style_total_row(ws, total_row, 1, 8)
    draw_borders(ws, 1, total_row, 1, 8)

    agencies_without_idp = len(agencies) - len(agencies_with_idp)
    note = (
        "%d further agencies in the base have no Deployed IDP use cases (see Prevalence)."
        % agencies_without_idp
    )
    ws.cell(row=total_row + 2, column=1, value=note)

    set_widths(ws, [46, 8, 8, 8, 8, 8, 10, 18])
    ws.freeze_panes = "B2"


def hypothesis_rows(pooled_results, deployed_results):
    """(quantity, formula template, pooled value, deployed value, format, method).

    In a template, {c} is this column of the sheet and {t} is the matching
    column of Tier_Counts.
    """
    h1_yes = "T1 exceeds next tier"
    h2_yes = "T5 share below 5%"
    no = "Not significant"

    def h1_result(results):
        return h1_yes if results["p1"] < ALPHA else no

    def h2_result(results):
        return h2_yes if results["p2"] < ALPHA else no

    pooled = pooled_results
    deployed = deployed_results
    return [
        (
            "N use cases",
            "=Tier_Counts!{t}7",
            pooled["n"],
            deployed["n"],
            "0",
            "Total coded use cases",
        ),
        ("T1 count (k)", "=Tier_Counts!{t}2", pooled["k"], deployed["k"], "0", ""),
        ("T1 share", "={c}3/{c}2", pooled["share"], deployed["share"], "0.0%", ""),
        (
            "T1 share 95% CI, lower",
            "=_xlfn.BETA.INV(0.025,{c}3,{c}2-{c}3+1)",
            pooled["lo"],
            deployed["lo"],
            "0.0%",
            "Clopper-Pearson",
        ),
        (
            "T1 share 95% CI, upper",
            "=_xlfn.BETA.INV(0.975,{c}3+1,{c}2-{c}3)",
            pooled["hi"],
            deployed["hi"],
            "0.0%",
            "Clopper-Pearson",
        ),
        (
            "Next-largest tier",
            "=INDEX(Tier_Counts!$A$3:$A$6,MATCH(MAX(Tier_Counts!{t}3:{t}6),Tier_Counts!{t}3:{t}6,0))",
            pooled["nxt"],
            deployed["nxt"],
            "@",
            "Largest of T2-T5",
        ),
        (
            "Next-largest tier count",
            "=MAX(Tier_Counts!{t}3:{t}6)",
            pooled["k2"],
            deployed["k2"],
            "0",
            "",
        ),
        ("H1 n (T1 + next tier)", "={c}3+{c}8", pooled["n1"], deployed["n1"], "0", ""),
        (
            "H1 p-value (one-sided exact binomial, p0 = 0.5)",
            "=1-_xlfn.BINOM.DIST({c}3-1,{c}9,0.5,TRUE)",
            pooled["p1"],
            deployed["p1"],
            "0.0000",
            "H0: T1 and next tier equally likely",
        ),
        (
            "H1 result (alpha = 0.05)",
            '=IF({c}10<0.05,"T1 exceeds next tier","Not significant")',
            h1_result(pooled),
            h1_result(deployed),
            "@",
            "",
        ),
        ("T5 count", "=Tier_Counts!{t}6", pooled["t5"], deployed["t5"], "0", ""),
        ("T5 share", "={c}12/{c}2", pooled["t5share"], deployed["t5share"], "0.0%", ""),
        (
            "H2 p-value (exact binomial, P(X <= T5 count | n, 0.05))",
            "=_xlfn.BINOM.DIST({c}12,{c}2,0.05,TRUE)",
            pooled["p2"],
            deployed["p2"],
            "0.0000",
            "H0: T5 share >= 5%",
        ),
        (
            "T5 share one-sided 95% upper bound",
            "=1-0.05^(1/{c}2)",
            pooled["ub"],
            deployed["ub"],
            "0.0%",
            "Valid for T5 count = 0",
        ),
        (
            "H2 result (alpha = 0.05)",
            '=IF({c}14<0.05,"T5 share below 5%","Not significant")',
            h2_result(pooled),
            h2_result(deployed),
            "@",
            "",
        ),
    ]


def fill_template(template, sheet_column, tier_counts_column):
    return template.replace("{c}", sheet_column).replace("{t}", tier_counts_column)


def match_formula(row, live_letter, check_letter, is_text):
    live = "%s%d" % (live_letter, row)
    check = "%s%d" % (check_letter, row)
    if is_text:
        return '=IF(%s=%s,"OK","CHECK")' % (live, check)
    return '=IF(ABS(%s-%s)<0.000001,"OK","CHECK")' % (live, check)


def write_hypothesis_sheet(wb, pooled_results, deployed_results):
    ws = wb.create_sheet("Hypothesis_Tests")
    write_header(
        ws,
        1,
        [
            "Quantity",
            "Pooled (Deployed + Pilot), primary",
            "Pooled: Python check",
            "Pooled: match",
            "Deployed only",
            "Deployed: Python check",
            "Deployed: match",
            "Method",
        ],
    )

    rows = hypothesis_rows(pooled_results, deployed_results)
    for row, (
        quantity,
        template,
        pooled_value,
        deployed_value,
        number_format,
        method,
    ) in enumerate(rows, 2):
        is_text = number_format == "@"
        ws.cell(row=row, column=1, value=quantity)

        # Pooled counts are in Tier_Counts column E, Deployed in column C.
        ws.cell(row=row, column=2, value=fill_template(template, "B", "E"))
        ws.cell(row=row, column=5, value=fill_template(template, "E", "C"))
        python_check_cell(ws, row, 3, pooled_value)
        python_check_cell(ws, row, 6, deployed_value)
        for column in (2, 3, 5, 6):
            ws.cell(row=row, column=column).number_format = number_format

        ws.cell(row=row, column=4, value=match_formula(row, "B", "C", is_text))
        ws.cell(row=row, column=7, value=match_formula(row, "E", "F", is_text))
        ws.cell(row=row, column=8, value=method)

    draw_borders(ws, 1, len(rows) + 1, 1, 8)
    set_widths(ws, [52, 26, 20, 12, 22, 20, 12, 36])
    ws.freeze_panes = "B2"


def write_funnel_sheet(wb, funnel_rows, prevalence_total_row):
    ws = wb.create_sheet("Funnel")
    first_row = 4

    ws.cell(row=1, column=1, value="Overall deployed IDP share p0").font = BOLD_FONT
    p0_formula = "=Prevalence!F%d/Prevalence!E%d" % (
        prevalence_total_row,
        prevalence_total_row,
    )
    ws.cell(row=1, column=3, value=p0_formula).number_format = "0.00%"

    write_header(
        ws,
        first_row - 1,
        [
            "Agency",
            "Deployed IDP (k)",
            "Deployed base (n)",
            "Share",
            "P(X >= k | n, p0)",
            "P(X <= k | n, p0)",
            "95% flag",
            "99.8% flag",
            "95% lower limit (share)",
            "95% upper limit (share)",
            "99.8% lower limit (share)",
            "99.8% upper limit (share)",
            "Python: P(X >= k)",
            "Python: 95% flag",
            "Python: 99.8% flag",
            "Match",
        ],
    )
    for offset, agency in enumerate(funnel_rows):
        row = first_row + offset
        prevalence_row = 2 + offset  # same agency order as Prevalence
        ws.cell(row=row, column=1, value="=Prevalence!A%d" % prevalence_row)
        ws.cell(row=row, column=2, value="=Prevalence!F%d" % prevalence_row)
        ws.cell(row=row, column=3, value="=Prevalence!E%d" % prevalence_row)
        ws.cell(row=row, column=4, value="=B%d/C%d" % (row, row)).number_format = "0.0%"

        upper_tail = "=IF(B%d=0,1,1-_xlfn.BINOM.DIST(B%d-1,C%d,$C$1,TRUE))" % (
            row,
            row,
            row,
        )
        lower_tail = "=_xlfn.BINOM.DIST(B%d,C%d,$C$1,TRUE)" % (row, row)
        ws.cell(row=row, column=5, value=upper_tail).number_format = "0.0000"
        ws.cell(row=row, column=6, value=lower_tail).number_format = "0.0000"
        for column, tail, label in (
            (7, FUNNEL_TAIL_95, "95%"),
            (8, FUNNEL_TAIL_998, "99.8%"),
        ):
            flag = (
                '=IF(E%d<=%s,"Above %s limit",IF(F%d<=%s,"Below %s limit","Within"))'
                % (
                    row,
                    tail,
                    label,
                    row,
                    tail,
                    label,
                )
            )
            ws.cell(row=row, column=column, value=flag)

        limits = agency["l95"] + agency["l998"]
        for column, value in zip((9, 10, 11, 12), limits, strict=True):
            python_check_cell(ws, row, column, value, "0.0%")
        python_check_cell(ws, row, 13, agency["u"], "0.0000")
        python_check_cell(ws, row, 14, agency["f95"])
        python_check_cell(ws, row, 15, agency["f998"])
        match = '=IF(AND(ABS(E%d-M%d)<0.000001,G%d=N%d,H%d=O%d),"OK","CHECK")' % (
            row,
            row,
            row,
            row,
            row,
            row,
        )
        ws.cell(row=row, column=16, value=match)

    last_row = first_row - 1 + len(funnel_rows)
    draw_borders(ws, first_row - 1, last_row, 1, 16)

    summary = [
        ("Agencies above the 95% limit", '=COUNTIF(G4:G%d,"Above*")' % last_row),
        (
            "Agencies outside the 99.8% limits",
            '=COUNTIF(H4:H%d,"Above*")+COUNTIF(H4:H%d,"Below*")' % (last_row, last_row),
        ),
        ("Agencies with zero Deployed IDP use cases", "=COUNTIF(B4:B%d,0)" % last_row),
    ]
    for row, (label, formula) in enumerate(summary, last_row + 2):
        ws.cell(row=row, column=1, value=label).font = BOLD_FONT
        ws.cell(row=row, column=3, value=formula)
    note = "Limits (columns I-L) are linear interpolations of the exact binomial limits for each agency base n; flags use the exact tail probabilities."
    ws.cell(row=last_row + 6, column=1, value=note)

    set_widths(ws, [46, 12, 12, 9, 14, 14, 18, 18, 14, 14, 14, 14, 14, 18, 18, 8])
    ws.freeze_panes = "B4"


def higher_tier_share(use_cases):
    return float(use_cases.tier.isin(HIGHER_TIERS).sum() / len(use_cases))


def write_sourcing_sheet(wb, use_cases):
    ws = wb.create_sheet("Sourcing")
    stage_range = coded_range("development_stage")
    sourcing_range = coded_range("contracting_usage")
    tier_range = coded_range("tier")
    deployed = use_cases[use_cases.development_stage == DEPLOYED]
    total_row = 2 + len(SOURCING_GROUPS)

    write_header(
        ws,
        1,
        ["Sourcing (contracting_usage)", "Value in data"]
        + TIERS
        + ["Total", "T3+ count", "T3+ share", "Python check: T3+ share"],
    )
    for row, (label, value) in enumerate(SOURCING_GROUPS, 2):
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value=value)
        for offset in range(len(TIERS)):
            tier_letter = get_column_letter(3 + offset)
            formula = '=COUNTIFS(%s,"Deployed",%s,$B%d,%s,%s$1)' % (
                stage_range,
                sourcing_range,
                row,
                tier_range,
                tier_letter,
            )
            ws.cell(row=row, column=3 + offset, value=formula)
        ws.cell(row=row, column=8, value="=SUM(C%d:G%d)" % (row, row))
        ws.cell(row=row, column=9, value="=E%d+F%d+G%d" % (row, row, row))
        ws.cell(row=row, column=10, value="=I%d/H%d" % (row, row)).number_format = (
            "0.0%"
        )
        group = deployed[deployed.contracting_usage == value]
        python_check_cell(ws, row, 11, higher_tier_share(group), "0.0%")

    ws.cell(row=total_row, column=1, value="Total")
    for column in range(3, 10):
        letter = get_column_letter(column)
        formula = "=SUM(%s2:%s%d)" % (letter, letter, total_row - 1)
        ws.cell(row=total_row, column=column, value=formula)
    share_formula = "=I%d/H%d" % (total_row, total_row)
    ws.cell(row=total_row, column=10, value=share_formula).number_format = "0.0%"
    python_check_cell(ws, total_row, 11, higher_tier_share(deployed), "0.0%")
    style_total_row(ws, total_row, 1, 11)
    draw_borders(ws, 1, total_row, 1, 11)

    note = "Deployed use cases only. T3+ = rows coded T3, T4 or T5. contracting_usage is self-reported; vendor_name is not used."
    ws.cell(row=total_row + 2, column=1, value=note)
    ws.cell(row=total_row + 3, column=1, value="Deployed rows counted above")
    ws.cell(row=total_row + 3, column=8, value="=H%d" % total_row)
    ws.cell(row=total_row + 4, column=1, value="Deployed rows in Coded_Use_Cases")
    deployed_count = '=COUNTIF(%s,"Deployed")' % coded_range(
        "development_stage", absolute=False
    )
    ws.cell(row=total_row + 4, column=8, value=deployed_count)

    set_widths(ws, [36, 26, 7, 7, 7, 7, 7, 8, 10, 10, 22])
    ws.freeze_panes = "C2"


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    # Load
    data = load_inputs(get_source_dir())

    # Filter
    keyword_counts = keyword_screen_counts(data["keyword_summary"])
    dropped = duplicate_rows_dropped(data["duplicates"])
    merged_away = cder_rows_merged_away(data["coded_rows"])
    assert len(data["use_cases"]) == EXPECTED_USE_CASES
    assert dropped == EXPECTED_DUPLICATE_ROWS
    assert len(merged_away) == EXPECTED_MERGED_AWAY

    # Count
    deployed, pilot, pooled = tier_counts_by_stage(data["use_cases"])
    agencies = agency_prevalence_table(
        data["inventory"], data["use_cases"], merged_away, dropped
    )
    assert agencies.base.sum() == EXPECTED_DEPLOYED_BASE
    assert agencies.idp.sum() == EXPECTED_DEPLOYED_IDP
    assert len(agencies) == EXPECTED_AGENCIES

    # Test
    pooled_results = test_hypotheses(pooled)
    deployed_results = test_hypotheses(deployed)
    p0 = agencies.idp.sum() / agencies.base.sum()
    funnel_rows = funnel_analysis(agencies, p0)
    flagged = [
        (f["agency"], f["k"], f["n"], round(f["u"], 4), f["f95"], f["f998"])
        for f in funnel_rows
        if f["f95"] != "Within" or f["f998"] != "Within"
    ]
    print("funnel flags:", flagged)

    # Write
    wb = Workbook()
    write_readme_sheet(wb, read_tier_definitions())
    write_sample_flow_sheet(wb, data, keyword_counts, dropped, merged_away)
    write_coded_use_cases_sheet(wb, data["use_cases"])
    write_tier_counts_sheet(wb, deployed, pilot, pooled)
    prevalence_total_row = write_prevalence_sheet(wb, agencies)
    write_agency_tier_sheet(wb, agencies)
    write_hypothesis_sheet(wb, pooled_results, deployed_results)
    write_funnel_sheet(wb, funnel_rows, prevalence_total_row)
    write_sourcing_sheet(wb, data["use_cases"])
    wb.save(OUTPUT_XLSX)

    values = dict(
        HP=pooled_results,
        HD=deployed_results,
        cD=deployed,
        cP=pilot,
        P0=p0,
        fun=funnel_rows,
    )
    with open(OUTPUT_VALUES_JSON, "w") as f:
        json.dump(values, f, default=float)

    print("saved", OUTPUT_XLSX)
    print("HP", pooled_results)
    print("HD", deployed_results)


if __name__ == "__main__":
    main()
