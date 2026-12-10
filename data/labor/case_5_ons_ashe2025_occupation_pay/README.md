# ONS occupation pay alerts, V2.1

Identify four-digit occupations whose median hourly pay excluding overtime is at least £0.50 below each of their own published major, sub-major and minor group medians. The report gives the lowest of those three published medians, its SOC code and the shortfall against it. The most specific tied ancestor is selected. Published group estimates are used directly.

## Source and revision

The input uses 121 records from the revised ONS ASHE 2025 Table 14.6a Full-Time sheet for UK SOC major groups 5 and 9. It preserves 91 occupational units, 30 published group estimates, identifiers, order and suppression markers. Metadata contains the public download, member name, hashes and licence. In both workbooks the four business row levels are major, sub-major, minor and unit occupation. The numeric fields, SOC identifier columns and units do not add levels.

In V1 the unit 5211 was matched to the published median of its minor group 521. Major 5 and sub-major 52 served only as report groups; dropping those scopes from the calculation still reproduced all 13 selected records. V2 changed the lookup and eligibility rule and rebuilt the selected report. V2.1 clarifies the input legend: x denotes an estimate suppressed on quality grounds because its coefficient of variation exceeds 20%. All 121 source records and the V2 Gold are unchanged.

## Why all three scopes matter

| Omitted scope | Published example | Correct V2 | Result after omission |
| --- | --- | --- | --- |
| Major | 5221 Metal machining setters and setter-operators, £17.40 | Major 5 at £17.01 gives +£0.39, excluded | Minor 522 at £18.46 gives −£1.06, wrongly included |
| Sub-major | 5423 Print finishing and binding workers, £13.47 | Sub-major 54 at £14.60 gives −£1.13 | Minor 542 at £15.51 gives −£2.04, with the wrong benchmark code |
| Minor | 5213 Welding trades, £16.33 | Minor 521 at £16.69 gives −£0.36, excluded | Major 5 at £17.01 gives −£0.68, wrongly included |

The four-digit unit determines the observation, e.g. 5312 qualifies at exactly −£0.50. Horticultural trades (5112) exercises the tie: both 51 and 511 publish £14.10, so 511 is reported. Sheet metal workers (5211) exercises retention of the source P10 suppression marker. Code-prefix matching is a valid way to find all three ancestors.

## Review

Run `python evaluate.py gold_output.xlsx` or the repository's `benchmark.runner.score(case_dir, submission)`. Run `python verify_reference.py path/to/official_member.xlsx` to verify all source facts and recompute the report via SOC codes and three separate integer-pence comparisons. Without the argument, it checks using the input only. Both instruction tracks use the same Gold and evaluator; Guided adds a short input locator. The evaluator accepts numeric constants and simple same-sheet arithmetic, including quoted sheet references and ROUND. Run `python verify_reference.py --check-evaluator` for the valid ROUND and invalid inline-comment regressions. It accepts movement of the report block and flexible cosmetic formatting.

OP2 (D1) derives the limiting reference and unit-level gap. OP7 (T1) re-encodes the actual occupational group intervals over the eligible records, so changes to the OP2 eligibility result can change those spans. Rank is not used. The provisional difficulty is L4 under V2.2. This revision has offline verification only and is pending human review and an Agent pilot.
