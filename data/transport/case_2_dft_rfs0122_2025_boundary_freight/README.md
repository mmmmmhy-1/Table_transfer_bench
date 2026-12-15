# DfT 2025 regional road-freight boundary profile

Review candidate for Table Transformation Benchmark V2.2. One input worksheet contains the two genuine RFS0122 measurement schedules: goods lifted and goods moved. The output is one 15-row, 16-column report with three semantic header levels. There is no second output table.

## Task

Reconcile origin/destination identities across opposite matrix orientations. For each published geography, use its own diagonal and UK margins to derive boundary flows; divide matched tonne-kilometres by tonnes for average haul. Find the largest disclosed destination outside its scope among disjoint leaf areas, resolving ties by code and preserving unavailable/undefined states.

The geographic hierarchy matters to the answer. North West's published origin total is 174 million tonnes; summing all numeric destination columns gives 685 because England, Great Britain and UK overlap. Reversing the lower matrix axes changes its outbound goods moved from 11,022 to 10,672 million tonne-km. For Wales, the eligible winning destination is West Midlands (6 million tonnes, tied with South West and selected by code); the England control of 24 million tonnes is ineligible. Great Britain's external Northern Ireland observation is [low], so its three destination fields remain blank even though the independently rounded boundary estimate is numeric. UK boundary quantities are zero, while the corresponding mean-haul ratios are blank.

## Source and transformations

Official [DfT domestic road-freight tables](https://www.gov.uk/government/statistical-data-sets/domestic-road-freight-activity-rfs01), RFS0122 for 2025, May 2026 release. [Direct official ODS](https://assets.publishing.service.gov.uk/media/6a0712dc5f39105e0848a346/rfs0122.ods). Coverage is UK activity of **GB-registered HGVs**. Reuse is under the Open Government Licence v3.0, except where otherwise stated.

All 450 matrix observations are retained. The input introduces semantic geography merges and transposes only the goods-moved schedule, with its direction explicitly labelled. Input notes preserve source marker meanings and explain independent rounding. Source SHA-256 and the complete range mapping are in metadata.json; the official ODS is directly downloadable and is not duplicated inside this eight-file package.

## Files and use

Give an agent only input.xlsx and one instruction file. instruction_guided.txt adds input locations at the beginning and ends with the exact Discovery text. Keep the remaining files with the reviewer.

Python 3.10+ and openpyxl 3.1+ are sufficient; dependencies are recorded in metadata. From this folder:

```bash
python -m pip install 'openpyxl>=3.1,<4'
python evaluate.py submission.xlsx
python verify_reference.py
python verify_reference.py --self-test
python verify_reference.py --official /path/to/rfs0122.ods
```

evaluate(path) returns a dictionary containing hard_task_success. Its expected result comes from the SHA-256-pinned input, not Gold. It permits translation of the entire report and ordinary styling changes, while checking types, all values, true blanks, ordered codes, semantic merges, worksheet count and extra content. Supported arithmetic formulas are parsed with Excel lexical rules and bounded same-sheet references; supplied caches must agree. Stored values are checked with absolute tolerance 1e-8 and relative tolerance 1e-10. The expected body has 189 numeric cells, 43 text cells and 8 true blanks.

verify_reference.py takes an independent route: standard-library OOXML parsing, Fraction-based calculations and direct comparison of all reference values and cached results. --official additionally reconciles every observation against the downloaded ODS and checks its published-file hash. Neither command overwrites a delivered file. --online can download that exact official ODS in memory; a blocked connection is reported clearly rather than being labelled a successful verification.

The annotations are OP6-J4 + OP2-D4 + OP7-T3, with provisional L4 based on multiple semantic operations and complex structure. This is not an empirical difficulty claim. Human review and an isolated real-agent trial remain pending. Integration uses the current repository's case_verifier route, without an archive exemption or an adapter edit.

## Repository acceptance

Validated in a temporary copy of `mmmmmhy-1/Table_transfer_bench` `candidates` at `8af15fd76e86ea02b7226f3c60e1a57cde238a37`, with these three new candidates registered (44 cases total). `python scripts/check_cases.py --without-docker` passed: 44/44 Gold evidence checks, 44 unit tests passed and one Docker integration test skipped, plus the repository example checks. No remote files were changed. Human review and an isolated agent trial are still pending.
