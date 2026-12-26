"""Inter-coder reliability between the primary coder and the second coder.

Inputs:  coding/coding_eae_v1.0_2026-12-13.json (primary coder, eae),
         coding/coding_add_initial_v1.0_2026-12-23.json (second coder, initial pass),
         coding/coding_add_calibrated_v1.0_2026-12-25.json (second coder, post-calibration pass),
         inputs/source/inventory.csv (development stage of each row).
Outputs: agreement, Cohen's kappa and confusion matrices printed to the screen.
Run:     python3 scripts/compute_kappa.py
"""

import csv
import json
from collections import Counter
from pathlib import Path

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
REPO_DIR = Path(__file__).resolve().parents[1]
INVENTORY_CSV = REPO_DIR / "inputs" / "source" / "inventory.csv"
PRIMARY_JSON = REPO_DIR / "coding" / "coding_eae_v1.0_2026-12-13.json"
SECOND_CODER_PASSES = {
    "initial": REPO_DIR / "coding" / "coding_add_initial_v1.0_2026-12-23.json",
    "post-calibration": REPO_DIR
    / "coding"
    / "coding_add_calibrated_v1.0_2026-12-25.json",
}

# ---------------------------------------------------------------------------
# Data values
# ---------------------------------------------------------------------------
DECISIONS = ["include", "exclude", "unsure"]
BINARY = ["include", "not include"]
TIERS = ["T1", "T2", "T3", "T4", "T5"]
DEPLOYED = "Deployed"


# ---------------------------------------------------------------------------
# Load
# ---------------------------------------------------------------------------
def load_stages():
    """Development stage of each inventory row, keyed by source_row (1-based)."""
    with open(INVENTORY_CSV, newline="", encoding="utf-8") as f:
        rows = list(csv.DictReader(f))
    return {i: row["development_stage"] for i, row in enumerate(rows, start=1)}


def load_coding(path):
    """Coding export records keyed by source_row."""
    with open(path, encoding="utf-8") as f:
        export = json.load(f)
    return {record["source_row"]: record for record in export["records"]}


# ---------------------------------------------------------------------------
# Agreement
# ---------------------------------------------------------------------------
def cohen_kappa(a, b, categories, weights=None):
    """Cohen's kappa. weights: None (unweighted), "linear" or "quadratic"."""
    n = len(a)
    k = len(categories)
    index = {c: i for i, c in enumerate(categories)}

    def agreement_weight(i, j):
        if weights is None:
            return 1.0 if i == j else 0.0
        if weights == "linear":
            return 1 - abs(i - j) / (k - 1)
        return 1 - ((i - j) / (k - 1)) ** 2

    observed = sum(agreement_weight(index[x], index[y]) for x, y in zip(a, b)) / n
    count_a = Counter(a)
    count_b = Counter(b)
    expected = (
        sum(
            agreement_weight(i, j) * count_a[categories[i]] * count_b[categories[j]]
            for i in range(k)
            for j in range(k)
        )
        / n**2
    )
    return (observed - expected) / (1 - expected)


def confusion_matrix(a, b, categories):
    counts = Counter(zip(a, b))
    return [[counts[(x, y)] for y in categories] for x in categories]


def binary(decision):
    return "include" if decision == "include" else "not include"


def print_matrix(matrix, categories, row_label):
    width = max(len(c) for c in categories + [row_label])
    print(" " * width, "  ".join(c.rjust(width) for c in categories))
    for category, row in zip(categories, matrix):
        print(category.ljust(width), "  ".join(str(v).rjust(width) for v in row))


def compare(primary, second, rows, label):
    """Screening and tier agreement on the given rows."""
    print(f"\n{label}: {len(rows)} rows")

    a3 = [primary[r]["decision"] for r in rows]
    b3 = [second[r]["decision"] for r in rows]
    exact3 = sum(x == y for x, y in zip(a3, b3))
    print(
        f"  screening, 3-class: exact {exact3}/{len(rows)}"
        f" ({exact3 / len(rows):.1%}), kappa {cohen_kappa(a3, b3, DECISIONS):.3f}"
    )
    ab = [binary(x) for x in a3]
    bb = [binary(x) for x in b3]
    exactb = sum(x == y for x, y in zip(ab, bb))
    print(
        f"  screening, binary:  exact {exactb}/{len(rows)}"
        f" ({exactb / len(rows):.1%}), kappa {cohen_kappa(ab, bb, BINARY):.3f}"
    )
    print("  screening confusion (rows: eae, columns: second coder)")
    print_matrix(confusion_matrix(a3, b3, DECISIONS), DECISIONS, "eae \\ second")

    both = [
        r
        for r in rows
        if primary[r]["decision"] == "include" and second[r]["decision"] == "include"
    ]
    ta = [primary[r]["tier"] for r in both]
    tb = [second[r]["tier"] for r in both]
    n = len(both)
    exact = sum(x == y for x, y in zip(ta, tb))
    within1 = sum(abs(TIERS.index(x) - TIERS.index(y)) <= 1 for x, y in zip(ta, tb))
    print(f"  tier, rows included by both coders: n = {n}")
    print(
        f"    exact {exact}/{n} ({exact / n:.1%}), within 1 tier {within1}/{n} ({within1 / n:.1%})"
    )
    print(
        f"    kappa unweighted {cohen_kappa(ta, tb, TIERS):.3f},"
        f" linear {cohen_kappa(ta, tb, TIERS, 'linear'):.3f},"
        f" quadratic {cohen_kappa(ta, tb, TIERS, 'quadratic'):.3f}"
    )
    print("  tier confusion (rows: eae, columns: second coder)")
    print_matrix(confusion_matrix(ta, tb, TIERS), TIERS, "eae \\ second")
    t5 = sum(second[r].get("tier") == "T5" for r in rows)
    print(
        f"  T5 rows, second coder: {t5}; primary coder: {sum(primary[r].get('tier') == 'T5' for r in rows)}"
    )


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    stages = load_stages()
    primary = load_coding(PRIMARY_JSON)
    all_rows = sorted(primary)
    deployed_rows = [r for r in all_rows if stages[r] == DEPLOYED]

    for name, path in SECOND_CODER_PASSES.items():
        second = load_coding(path)
        if set(second) != set(primary):
            raise SystemExit(
                f"{path.name}: source_row values differ from the primary export"
            )
        print(f"\n=== {name} pass: {path.name} ===")
        compare(primary, second, all_rows, "all rows")
        compare(primary, second, deployed_rows, "deployed only")


if __name__ == "__main__":
    main()
