# Hypothesis results (rubric v1.0, 2026-12-14)
Data: included_coded_v2_merged.csv (CDEROne merged). Tests: exact binomial; CIs: Clopper-Pearson.

| | Pooled Deployed+Pilot (n=74) | Deployed only (n=50) |
|---|---|---|
| T1 share (95% CI) | 38 (51.4%, 39.4-63.1%) | 25 (50.0%, 35.5-64.5%) |
| H1: T1 vs next tier (T3), one-sided exact binomial | 38 vs 18, p = 0.005 | 25 vs 13, p = 0.036 |
| T5 (one-sided 95% upper bound) | 0 (<= 4.0%) | 0 (<= 5.8%) |
| H2: T5 share < 5%, exact binomial | p = 0.022 | p = 0.077 |

Tier counts. Deployed: T1 25, T2 9, T3 13, T4 3, T5 0. Pilot: T1 13, T2 6, T3 5, T4 0, T5 0.

## Supportable claims (scope: reported use cases, 2025 inventory)
- IDP is a small share of reported deployed AI use cases: 50 of 1,031 (4.8%).
- H1: pure capture (T1) is the most common tier, 50% of deployed IDP (95% CI 36-64%), more common than the next tier, T3 (p = 0.036 deployed; 0.005 pooled).
- H2: no reported IDP use case describes autonomous decisions (0/50, upper bound 5.8%; pooled < 5%, p = 0.022).
- Higher tiers are thin: T3 13/50 deployed, T4 3/50 (T4 is coded from HI_justification).

## Not supportable
- T1 is a majority (CI crosses 50%); practice beyond reporting; agency differences (funnel flags only Treasury); causes of T1 concentration.

## Caveats to state
- Pooling chosen after the deployed-only H2 result; report both columns.
- Inventory is a census of reported cases; tests assume a superpopulation.
- Rows cluster by agency; exact tests assume independence.
