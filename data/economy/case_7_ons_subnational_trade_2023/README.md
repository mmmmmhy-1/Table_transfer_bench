# Regional trade reconciliation · 2023 · V2

Which markets drive regional balances, and how much of Worldwide imports lacks a partner breakdown? These are aggregates of the supplied records. England, Great Britain and All allocated overlap. All areas includes Unknown and Extra regio once each. No independent published UK total is supplied.

Source: [ONS Subnational trade time series, 2016–2023](https://www.ons.gov.uk/businessindustryandtrade/internationaltrade/datasets/subnationaltradetimeseries), released 6 August 2025 and updated 8 August 2025. The selected figures are 2023, all industries, ITL1 areas, current-price £ million, from Tables 1, 2, 3, 8 and 9. These are official statistics in development. The [official workbook](https://www.ons.gov.uk/file?uri=/businessindustryandtrade/internationaltrade/datasets/subnationaltradetimeseries/2016to2023/subnationaltradetimeseries2016to2023.xlsx) was downloaded directly. Its SHA-256 is recorded in metadata. ONS content is available under the Open Government Licence v3.0 except where otherwise stated.

## Evidence

V1 input retained byte for byte. The first block has sector → market → flow, the second sector → Worldwide → flow. The output reverses market and sector and keeps direction as the third column level. Row labels group coverage under scope. No color is semantic.

For Great Britain, EU goods and services net to (156629 − 276611) + (168420 − 130045) = −81607 (£m). Swapping services markets gives +25296 while Worldwide stays −358. Adding Northern Ireland changes the Worldwide balance to +3701. Unknown imports of 67424 less 35663 and 24990 leave 6771. This is Worldwide-only service coverage, not rounding. Unknown services exports are [z] (not applicable). Missing market splits do not license zero estimates.

OP6 matches ITL identities, OP3 reduces them within each coverage, OP2 calculates signed balances and the import gap. OP7 reorients the headers independently. Equivalent reductions by code are valid. The provisional difficulty awaits human review and an isolated agent trial.

## Review

Give the agent only input.xlsx and one instruction. Both tracks require submission.xlsx. For catalog registration use case_relative_path and the identifiers in metadata.json. Tested against candidates 648242d with a temporary catalog entry.

    python evaluate.py submission.xlsx
    python verify_reference.py --check-evaluator
    python verify_reference.py --official subnationaltradetimeseries2016to2023.xlsx

The verifier reads source XML by published column identities and sums area-level differences independently of the evaluator. It checks all cells and semantic merges, including true zero, blanks and [z]. The official comparison covers the selected observations only. Docker and agent trials have not been run.
