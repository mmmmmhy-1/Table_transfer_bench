# Quadrant reach

2022–24 HURDAT2. Which fix maximizes the smallest of the four reported quadrant extents at each wind threshold? A maximum extent in each quadrant is not a continuous wind envelope.

The original ATCF key encodes basin, serial and season. The input columns follow maximum wind radii → wind threshold → quadrant. Wind (kt) is a separate intensity measure. The output rows follow season → basin → threshold. OP4-F2 supplies competition keys. OP2-D1 scores each threshold. OP3-G1 needs both inputs. OP7-T3 reorients threshold and groups the source fields.

In the 2022 Atlantic 34 kt comparison, input F58:I58 for EARL is 300, 360, 350, 320 nmi. The minimum is 300. IAN at F102:I102 has 420, 150, 120, 220. Optimizing a single extreme picks IAN despite its minimum of 120. F58 and J58 are both NE but refer to 34 and 50 kt (300 versus 110).

## Provenance

NOAA National Hurricane Center HURDAT2 · Atlantic and Northeast Pacific September 2026 files, 2022–24 AL and EP HU fixes

- [hurdat2-1851-2025-092326.txt](https://www.nhc.noaa.gov/data/hurdat/hurdat2-1851-2025-092326.txt)
- [hurdat2-nepac-1949-2025-092926.txt](https://www.nhc.noaa.gov/data/hurdat/hurdat2-nepac-1949-2025-092926.txt)

Select every HU fix including off-cycle observations for AL and EP seasons 2022–24. Preserve IDs, names, dates, times, peak wind and 12 quadrant radii. Merge storm labels over fixes.
See metadata.json for source hashes, license and transformation scope. The input layout and derived report are benchmark adaptations.

## Review and scoring

Reference revision c854f2e. Use the V2.2 block-relative convention. Give the agent only input.xlsx and one instruction. Guided prepends one input locator to the unaltered Discovery text. Gold is a local scoring reference. The evaluator reuses the ONS trade formula parser, with relative coordinates, meaningful merges and visible rows and columns. The verifier recomputes the records from input separately. Python 3.10+ and openpyxl 3.1 are sufficient.

    python verify_reference.py
    python evaluate.py submission.xlsx

The case uses a provisional difficulty label and awaits human review and isolated agent trials. No live service or external reference files are required for scoring.

## Record placement and annotation review

All derived records are rows in the sole continuous report (inline_rows). G1 summarizes each season, basin and threshold by the maximum of the per-fix minima. Its witness fields all come from one winning fix. The witness selection is part of this grouped statistic.
