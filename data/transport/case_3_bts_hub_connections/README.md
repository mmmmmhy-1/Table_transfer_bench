# Transfer windows

For a one-day Boston transfer study, which scheduled pairs retain a 45-minute gap after delays? Same-hub pairings are analytical opportunities across airlines, not booking or passenger records. No connection guarantee is implied.

Inbound Arrival → Local time → HHMM and Outbound Departure → Local time → HHMM use the same local clock at the matching airport. OP6-J3 produces 444 ATL, 688 DEN, 549 DFW and 768 ORD pairs before filtering. OP2-D1 uses both legs. OP3-G1 counts the two windows and selects a representative pair. OP4-F1 separates destination city and state for OP7-T3 grouping.

At ORD, UA 1732 arrives at 14:00 with delay −33 and AA 529 departs for LAX at 15:00 with delay −2. Planned gap 60 minutes, actual 60 − 2 + 33 = 91. There are 16 scheduled ORD–LAX options, 15 retained. Direct decimal HHMM subtraction incorrectly counts 17. Across all groups 137 options qualify and 135 remain.

## Use of flight facts

The case uses 277 independently selected flight records from the public BTS February 2024 reporting-carrier release. The two schedules use a custom field selection and hierarchy. The report is an independent calculation. The original monthly archive and documentation are excluded. No separate monthly-file license was identified or is granted here.

The US basis for reusing the selected facts is the definition of [public information](https://www.law.cornell.edu/uscode/text/44/3502), [44 USC 3506(d)(4)](https://www.law.cornell.edu/uscode/text/44/3506) on agency restrictions subject to statutory exceptions and [DOT Order 1351.34, section 34.4.27](https://www.transportation.gov/sites/dot.gov/files/2023-04/Policy%20-%20Data%20Management%20-%201351.34.pdf). For the scope of copyright in factual compilations, see the [Copyright Office FAQ](https://www.copyright.gov/help/faq/faq-protect.html) and [Feist](https://www.law.cornell.edu/supremecourt/text/499/340). This assessment is limited to the facts used in these new tables.

## Provenance

US DOT BTS Reporting Carrier On-Time Performance · February 2024, 15 February Boston transfers

- [On_Time_Reporting_Carrier_On_Time_Performance_1987_present_2024_2.zip](https://transtats.bts.gov/PREZIP/On_Time_Reporting_Carrier_On_Time_Performance_1987_present_2024_2.zip)

Select 2024-02-15 BOS arrivals at ATL DEN DFW ORD and departures from these hubs to LAX SAN SFO SJC PDX SEA. Retain reporting carrier, flight number, airport and city labels, scheduled local times and signed delays. All selected flights operated without diversion.
See metadata.json for source hashes, license and transformation scope. The input layout and derived report are benchmark adaptations.

## Review and scoring

Reference revision c854f2e. Use the V2.2 block-relative convention. Give the agent only input.xlsx and one instruction. Guided prepends one input locator to the unaltered Discovery text. Gold is a local scoring reference. The evaluator reuses the ONS trade formula parser, with relative coordinates, meaningful merges and visible rows and columns. The verifier recomputes the records from input separately. Python 3.10+ and openpyxl 3.1 are sufficient.

    python verify_reference.py
    python evaluate.py submission.xlsx

The case uses a provisional difficulty label and awaits human review and isolated agent trials. No live service or external reference files are required for scoring.

## Record placement and annotation review

All derived records are rows in the sole continuous report (inline_rows). HH:MM is a display contract for two selected times. Both input columns already share the same clock notation. This display change is not counted as a separate normalization operation.
