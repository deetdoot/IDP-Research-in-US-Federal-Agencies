"""Check that the files of the IDP content analysis agree with each other.

Inputs:  coding/ (coding export), results/tables/ (coded rows) and inputs/
         (OMB inventory.csv, the two screened lists, duplicate decisions).
Outputs: a list of checks and counts printed to the screen; nothing is written.
Run:     python3 scripts/verify.py
"""

import collections
import json
import os
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
REPO_DIR = Path(__file__).resolve().parents[1]
INPUTS_DIR = REPO_DIR / "inputs"
CODING_EXPORT_JSON = REPO_DIR / "coding" / "coding_eae_v1.0_2026-12-13.json"
CODED_ROWS_CSV = REPO_DIR / "results" / "tables" / "included_coded.csv"
MERGED_USE_CASES_CSV = REPO_DIR / "results" / "tables" / "included_coded_v2_merged.csv"

# Relative to the inputs folder (see get_source_dir).
INVENTORY_CSV = "source/inventory.csv"
FINAL_LIST_CSV = "source/Final Filtered List of AI tools.csv"
SCREENED_LIST_CSV = "source/Filtered Tools - inventory.csv"
DUPLICATE_DECISIONS_CSV = "filter/duplicate_decisions.csv"

# ---------------------------------------------------------------------------
# Data values
# ---------------------------------------------------------------------------
DEPLOYED = "Deployed"
EXCLUDED_STAGES = ["Retired", "Pre-deployment", ""]
CDER_SYSTEM_NAME = "CDEROne"
CDER_KEPT_ROW = 1986  # the 7 CDEROne rows are merged into this one
HHS = "Department of Health and Human Services"
DOJ = "Department of Justice"


# ---------------------------------------------------------------------------
# Load
# ---------------------------------------------------------------------------
def get_source_dir():
    """inputs/ in this repo, or another folder with the same layout if IDP_SRC is set."""
    return os.environ.get("IDP_SRC", str(INPUTS_DIR))


def read_text_csv(path):
    """Read a CSV keeping every value as text and blanks as empty strings."""
    return pd.read_csv(path, keep_default_na=False, dtype=str)


def load_inputs(source_dir):
    inventory = read_text_csv(os.path.join(source_dir, INVENTORY_CSV))
    # source_row is the 1-based data row number in the inventory
    inventory["source_row"] = range(1, len(inventory) + 1)

    final_list = read_text_csv(os.path.join(source_dir, FINAL_LIST_CSV))
    final_list["source_row"] = final_list.source_row.astype(int)

    screened_list = read_text_csv(os.path.join(source_dir, SCREENED_LIST_CSV))
    screened_list["source_row"] = screened_list.source_row.astype(int)

    with open(CODING_EXPORT_JSON) as f:
        coding_export = json.load(f)

    return {
        "inventory": inventory,
        "final_list": final_list,
        "screened_list": screened_list,
        "duplicates": pd.read_csv(os.path.join(source_dir, DUPLICATE_DECISIONS_CSV)),
        "records": pd.DataFrame(coding_export["records"]),
        "coded_rows": pd.read_csv(CODED_ROWS_CSV),
        "use_cases": pd.read_csv(MERGED_USE_CASES_CSV),
    }


# ---------------------------------------------------------------------------
# Checks
# ---------------------------------------------------------------------------
def check_source_rows(inventory, final_list):
    """source_row in the final list points at the same inventory row."""
    matched = inventory.set_index("source_row").loc[final_list.source_row]
    same_id = (matched.id.values == final_list.id.values).all()
    same_name = (matched.use_case_name.values == final_list.use_case_name.values).all()
    print("source_row maps to inventory id:", same_id, "use_case_name:", same_name)


def check_screening(inventory, screened_list, duplicates, final_list):
    """Stage filter, keyword screen and duplicate removal. Returns the dropped rows."""
    print("inventory stages", inventory.development_stage.value_counts().to_dict())

    in_scope = inventory[~inventory.development_stage.isin(EXCLUDED_STAGES)]
    print("Deployed+Pilot rows", len(in_scope))

    screened_rows = set(screened_list.source_row)
    is_subset = screened_rows <= set(in_scope.source_row)
    print("filtered subset of stage rows", is_subset, len(screened_list))

    dropped_a = duplicates.source_row_a[duplicates.decision == "drop_a"]
    dropped_b = duplicates.source_row_b[duplicates.decision == "drop_b"]
    dropped = set(dropped_a) | set(dropped_b)
    dropped_details = inventory.set_index("source_row").loc[sorted(dropped)]
    dropped_details = dropped_details[["agency", "id", "development_stage"]]
    print("dropped", sorted(dropped), dropped_details.values.tolist())

    final_rows = set(final_list.source_row)
    print(
        "final = filtered - dropped:",
        final_rows == screened_rows - dropped,
        len(final_list),
    )
    return dropped


def check_coding(records, final_list, coded_rows):
    """The export covers the final list, and the coded CSV matches its includes."""
    covers_final_list = set(records.source_row) == set(final_list.source_row)
    decisions = records.decision.value_counts().to_dict()
    print(
        "json records == final list rows:", covers_final_list, len(records), decisions
    )

    included = records[records.decision == "include"]
    same_rows = set(coded_rows.source_row) == set(included.source_row)
    csv_tiers = coded_rows.set_index("source_row").tier.sort_index()
    json_tiers = included.set_index("source_row").tier.sort_index()
    same_tiers = (csv_tiers == json_tiers).all()
    print("coded csv == json includes:", same_rows, len(coded_rows), same_tiers)


def check_cder_merge(coded_rows, use_cases):
    """The 7 CDEROne rows become one use case at the highest of their tiers."""
    system_names = coded_rows.system_name_ato.fillna("")
    cder_rows = coded_rows[system_names.str.contains(CDER_SYSTEM_NAME)]
    print(
        "CDEROne rows",
        cder_rows.source_row.tolist(),
        cder_rows.tier.tolist(),
        cder_rows.development_stage.unique(),
    )

    expected_rows = set(coded_rows.source_row) - set(cder_rows.source_row)
    expected_count = len(coded_rows) - len(cder_rows) + 1
    same_rows = set(use_cases.source_row) == expected_rows | {CDER_KEPT_ROW}
    kept_row = use_cases[use_cases.source_row == CDER_KEPT_ROW]
    kept_details = kept_row[["id", "tier", "development_stage", "contracting_usage"]]
    print(
        "merged rows != coded minus CDER + 1:",
        len(use_cases),
        expected_count,
        same_rows,
        kept_details.values.tolist(),
    )

    coded_tiers = coded_rows.set_index("source_row").tier
    merged_tiers = use_cases.set_index("source_row").tier
    common_rows = [row for row in merged_tiers.index if row in coded_tiers.index]
    tiers_equal = (coded_tiers.loc[common_rows] == merged_tiers.loc[common_rows]).all()
    print(
        "tier equal on common rows:",
        tiers_equal,
        "merged CDER tier =max:",
        max(cder_rows.tier),
    )

    print(use_cases.groupby(["development_stage", "tier"]).size().unstack(fill_value=0))
    return cder_rows


def check_deployed_base(inventory, cder_rows, dropped):
    """Prevalence denominator: raw Deployed rows minus merged and duplicate rows."""
    deployed = inventory[inventory.development_stage == DEPLOYED]
    print("raw deployed", len(deployed))

    removed = (set(cder_rows.source_row) - {CDER_KEPT_ROW}) | dropped
    by_row = inventory.set_index("source_row")
    all_deployed = all(by_row.loc[row].development_stage == DEPLOYED for row in removed)
    print("removed deployed rows:", len(removed), all_deployed)

    base = len(deployed) - len(removed)
    print("base", base)

    raw_by_agency = deployed.groupby("agency_name").size()
    removed_by_agency = by_row.loc[sorted(removed)].groupby("agency_name").size()
    print(
        "HHS",
        raw_by_agency[HHS],
        "-",
        removed_by_agency.get(HHS),
        "DOJ",
        raw_by_agency[DOJ],
        "-",
        removed_by_agency.get(DOJ),
        "agencies",
        len(raw_by_agency),
    )


def describe_records(records, use_cases):
    print("exclude rules:")
    not_included = records[records.decision != "include"]
    rule_counts = collections.Counter(
        (record.decision, tuple(record.rules)) for record in not_included.itertuples()
    )
    print(rule_counts)

    deployed = use_cases[use_cases.development_stage == DEPLOYED]
    print(use_cases.contracting_usage.value_counts(dropna=False).to_dict())
    print(deployed.contracting_usage.value_counts(dropna=False).to_dict())

    # T4 is coded only from HI_justification
    t4_rows = use_cases[use_cases.tier == "T4"][["source_row", "id"]]
    print("merged HI-based T4 rows", t4_rows.values.tolist())
    print("guard: merged agency_name null?", use_cases.agency_name.isna().sum())


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    data = load_inputs(get_source_dir())

    check_source_rows(data["inventory"], data["final_list"])
    dropped = check_screening(
        data["inventory"], data["screened_list"], data["duplicates"], data["final_list"]
    )
    check_coding(data["records"], data["final_list"], data["coded_rows"])
    cder_rows = check_cder_merge(data["coded_rows"], data["use_cases"])
    check_deployed_base(data["inventory"], cder_rows, dropped)
    describe_records(data["records"], data["use_cases"])


if __name__ == "__main__":
    main()
