# Place coverage

How complete are USGS location strings, and which measured offset is smallest in each month? The suffix is a text category, not a geospatial assignment. Smallest distance describes the published reference point only.

UTC quarter → month → timestamp identifies the sampling time. Exact final text separates Japan from Japan region. OP4-F4 exposes the optional offset and reference. OP3-G1 uses these components to form observed months. OP3-G4 creates missing periods. OP7-T3 switches the row hierarchy to suffix → quarter → month. Month and event counts are distinct from winner attributes.

January has no Japan events but one Japan region event without a numerical offset. D16 must be 0 while D28 is 1 and E28 is 0. Neither row has a winner. Indonesia in January has nine events, eight with offsets. Its smallest offset is 9 km ESE of Jayapura. A missing distance cannot outrank this event.

## Provenance

USGS Earthquake Catalog · 2023 worldwide earthquakes M5.5 and above, ascending UTC time

- [query](https://earthquake.usgs.gov/fdsnws/event/1/query?format=csv&starttime=2023-01-01&endtime=2024-01-01&minmagnitude=5.5&eventtype=earthquake&orderby=time-asc)

Keep all 520 returned events, UTC, IDs, place, magnitude, type of magnitude and depth. Group rows by UTC quarter and month.
See metadata.json for source hashes, license and transformation scope. The input layout and derived report are benchmark adaptations.

## Review and scoring

Reference revision c854f2e. Use the V2.2 block-relative convention. Give the agent only input.xlsx and one instruction. Guided prepends one input locator to the unaltered Discovery text. Gold is a local scoring reference. The evaluator reuses the ONS trade formula parser, with relative coordinates, meaningful merges and visible rows and columns. The verifier recomputes the records from input separately. Python 3.10+ and openpyxl 3.1 are sufficient.

    python verify_reference.py
    python evaluate.py submission.xlsx

The case uses a provisional difficulty label and awaits human review and isolated agent trials. No live service or external reference files are required for scoring.

## Record placement and annotation review

All derived records are rows in the sole continuous report (inline_rows). G1 summarizes observation coverage. G4 inserts missing months in the same monthly series. An observed month with no measured offset still belongs to G1.
