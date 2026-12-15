# Directional wind peaks at four US airports

January 2023, four sampled UTC hours per day. The report compares counts and peak normal winds by direction. It is a benchmark extract, not an official climatology or a flight-planning product.

## Provenance and reconstruction

NOAA/NCEI [Global Hourly ISD](https://www.ncei.noaa.gov/products/land-based-station/integrated-surface-database), [WND specification](https://www.ncei.noaa.gov/pub/data/noaa/isd-format-document.pdf), positions 61–70, and [US weather data terms](https://www.weather.gov/disclaimer/). US government observations, credited to NOAA. No endorsement implied. Use the four exact API URLs in metadata.source.captures. Save each CSV under its 11-digit station identifier with .csv extension. SHA-256 pins the downloaded responses. Later NOAA revisions may require a new snapshot.

Retain FM-15 at UTC hours 00, 06, 12 and 18. All 496 date × station × hour keys are unique. The source minutes are constant per station. Retain WND verbatim. Group Boston Logan (KBOS) and LaGuardia (KLGA) under Atlantic, San Francisco (KSFO) and Los Angeles (KLAX) under Pacific. These are presentation groups. Call signs identify stations uniquely. The counting unit is an observation, not a day with continuous wind.

## Reviewer evidence

- Input I13 is KLGA on 10 January at 18:51 UTC. Its 290,5,V,0041,5 has a numeric bearing but variable type. Ignoring type gives 16 instead of 15 in P11. The quality checks alone do not remove it.
- B19 and F18 both record 360 degrees at hour 00 at different airports. KBOS has 10 northern reports with an 8.2 m/s peak; KLGA has 7 with a 10.8 m/s peak. KBOS at hour 06 has 12. At that hour 15 and 16 January tie at 8.2 m/s. I4 must be 15.
- The output three-level row path is Coast → Airport → Sector. The column metric labels are not three independent business dimensions. Coast is presentation only. Direction sector, airport and UTC hour determine membership.
- OP4-F1 exposes type, angle and speed. OP2-D3 assigns sectors before OP3-G1 counts and selects whole peak records. OP5-N3 scales the parsed speed and can follow selection. OP7-T3 rebuilds the grouping. Reading, sorting and ordinary filtering have no separate nodes.

## Run

Give the agent only input.xlsx and one instruction. Both tracks target submission.xlsx. Use Python 3.10+ and openpyxl 3.1. The evaluator reuses the candidate ONS trade arithmetic and relative-layout checks. As in Science58, preserve paired values from the same observation. As in the student skill analysis, aggregate the decoded field. No external files are needed for ordinary scoring.

    python evaluate.py submission.xlsx
    python verify_reference.py --check-evaluator
    python verify_reference.py --official PATH_TO_CSV_DIRECTORY

The reference verifier uses a separate pattern, modular classification and streaming winner selection. Full metadata and split checks require catalog registration. Validated in a review copy, no Docker or real-agent trial. L4 is provisional.
