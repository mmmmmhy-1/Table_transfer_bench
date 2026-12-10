# UK energy transformation and matched industry use, 2025

Reconstruct one balance by conversion process. Nine reported commodity entries carry signs. The two operator details for electricity generation must be consolidated, with signs classified first. A separate industry-use account supports five process matches. The reported output-to-input fraction describes the balance entries and cannot establish plant efficiency.

The input retains all 200 numeric cells from the two 2025 source accounts, including their controls. A three-tier commodity heading groups the columns, and merged row labels expose the source's process and operator hierarchy. Amounts are in thousand tonnes of oil equivalent at gross calorific values. The definition of “Other” is account-specific. Component sums can differ from a printed subtotal by rounding.

## Run

Use Python 3.10+ and openpyxl 3.1. Run the following from the case directory.

```sh
python evaluate.py gold_output.xlsx
python evaluate.py path/to/submission.xlsx
python verify_reference.py
python verify_reference.py --official /path/to/DUKES_1.1.xlsx
```

The verifier reconstructs the reference from the pinned input. The optional official check compares all 200 amounts against the SHA-256-pinned publisher file. The evaluator returns JSON with a binary score. Output placement and styling are free. Sheet name, merged hierarchy, record order, numeric values and genuine blanks are scored. Give the agent the input and one instruction version. The guided version adds only an input locator.

## Source

Department for Energy Security and Net Zero, *Digest of UK Energy Statistics 2026*, Table 1.1, “2025”, A14:K33. Contains public sector information licensed under the Open Government Licence v3.0. Links and both workbook fingerprints are recorded in metadata.json. [Publisher and workbook listing](https://www.gov.uk/government/statistics/energy-chapter-1-digest-of-united-kingdom-energy-statistics-dukes) · [Licence](https://www.nationalarchives.gov.uk/doc/open-government-licence/version/3/)
