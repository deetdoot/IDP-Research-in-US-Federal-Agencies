# Inter-coder reliability (rubric v1.0)

Primary coder: eae (`coding/coding_eae_v1.0_2026-12-13.json`). Second coder: add.
Initial pass: `coding/coding_add_initial_v1.0_2026-12-23.json`, coded independently.
Post-calibration pass: `coding/coding_add_calibrated_v1.0_2026-12-25.json`, after calibration and reconciliation of disputed tier boundaries; not an independent pass.
Reproduce: `python3 scripts/compute_kappa.py`.

Screening: include / exclude / unsure. Binary: include vs. not include (exclude or unsure).
Tier: rows included by both coders. Tiers T1-T5 treated as ordinal for weighted kappa.

| | Initial, all (n=130) | Initial, deployed (n=99) | Post-calibration, all (n=130) | Post-calibration, deployed (n=99) |
|---|---|---|---|---|
| Screening, 3-class exact | 100 (76.9%) | 80 (80.8%) | 99 (76.2%) | 80 (80.8%) |
| Screening, 3-class kappa | 0.552 | 0.628 | 0.539 | 0.628 |
| Screening, binary exact | 103 (79.2%) | 82 (82.8%) | 102 (78.5%) | 82 (82.8%) |
| Screening, binary kappa | 0.582 | 0.657 | 0.568 | 0.657 |
| Tier, included by both | n=60 | n=44 | n=59 | n=44 |
| Tier exact | 27 (45.0%) | 19 (43.2%) | 52 (88.1%) | 38 (86.4%) |
| Tier within 1 tier | 43 (71.7%) | 31 (70.5%) | 55 (93.2%) | 41 (93.2%) |
| Tier kappa, unweighted | 0.090 | 0.092 | 0.787 | 0.758 |
| Tier kappa, linear | 0.209 | 0.239 | 0.794 | 0.786 |
| Tier kappa, quadratic | 0.303 | 0.372 | 0.806 | 0.813 |
| T5 rows, second coder | 4 | 2 | 0 | 0 |

## Tier confusion matrices (rows: eae, columns: add)

Initial, all rows included by both (n=60):

| eae \\ add | T1 | T2 | T3 | T4 | T5 |
|---|---:|---:|---:|---:|---:|
| T1 | 24 | 1 | 7 | 2 | 1 |
| T2 | 5 | 0 | 4 | 1 | 0 |
| T3 | 5 | 2 | 3 | 2 | 1 |
| T4 | 0 | 0 | 1 | 0 | 1 |
| T5 | 0 | 0 | 0 | 0 | 0 |

Initial, deployed rows included by both (n=44):

| eae \\ add | T1 | T2 | T3 | T4 | T5 |
|---|---:|---:|---:|---:|---:|
| T1 | 17 | 1 | 5 | 2 | 0 |
| T2 | 2 | 0 | 3 | 1 | 0 |
| T3 | 4 | 2 | 2 | 2 | 1 |
| T4 | 0 | 0 | 1 | 0 | 1 |
| T5 | 0 | 0 | 0 | 0 | 0 |

Post-calibration, all rows included by both (n=59):

| eae \\ add | T1 | T2 | T3 | T4 | T5 |
|---|---:|---:|---:|---:|---:|
| T1 | 34 | 0 | 1 | 0 | 0 |
| T2 | 0 | 7 | 2 | 0 | 0 |
| T3 | 3 | 0 | 10 | 0 | 0 |
| T4 | 0 | 0 | 1 | 1 | 0 |
| T5 | 0 | 0 | 0 | 0 | 0 |

Post-calibration, deployed rows included by both (n=44):

| eae \\ add | T1 | T2 | T3 | T4 | T5 |
|---|---:|---:|---:|---:|---:|
| T1 | 25 | 0 | 0 | 0 | 0 |
| T2 | 0 | 4 | 2 | 0 | 0 |
| T3 | 3 | 0 | 8 | 0 | 0 |
| T4 | 0 | 0 | 1 | 1 | 0 |
| T5 | 0 | 0 | 0 | 0 | 0 |

## Screening confusion matrices (rows: eae, columns: add)

Initial, all rows (n=130):

| eae \\ add | include | exclude | unsure |
|---|---:|---:|---:|
| include | 60 | 20 | 0 |
| exclude | 5 | 40 | 0 |
| unsure | 2 | 3 | 0 |

Post-calibration, all rows (n=130):

| eae \\ add | include | exclude | unsure |
|---|---:|---:|---:|
| include | 59 | 21 | 0 |
| exclude | 5 | 40 | 0 |
| unsure | 2 | 3 | 0 |

Deployed rows (n=99), both passes:

| eae \\ add | include | exclude | unsure |
|---|---:|---:|---:|
| include | 44 | 12 | 0 |
| exclude | 4 | 36 | 0 |
| unsure | 1 | 2 | 0 |
