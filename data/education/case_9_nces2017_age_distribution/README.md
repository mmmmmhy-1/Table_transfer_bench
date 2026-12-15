# NCES 2017 enrollment age distribution — reverse-constructed input

The target is the **actual published lower percentage panel** of NCES Digest 2018, Table 303.50. Its native column tree has Undergraduate → control → institution level, while Postbaccalaureate has shorter control leaves. The task restores that existing report from leaf headcounts.

## What the agent does

The input has one worksheet and two compact Full-time/Part-time count panels. Reconstruct the All-students and sector/enrollment margins, exclude Age unknown from each denominator, calculate known-age percentage distributions, and build the original three-level table. Pooled percentages use pooled counts, not arithmetic averages. A positive value rounding to zero is `#`.

Output is one plain table: 33 body rows, 14 measures plus one hierarchical row stub, 434 numeric percentages and 28 `#` markers. These reviewer counts are intentionally absent from the agent instructions.

## Eight-file contract

`input.xlsx`, `gold_output.xlsx`, `instruction.txt`, `instruction_guided.txt`, `metadata.json`, `README.md`, `evaluate.py`, `verify_reference.py`.

Give the agent **only** `input.xlsx` and the chosen instruction. Guided prepends input locations to the exact complete Discovery text. No source PDF, answer, verifier, metadata or evaluator is an agent input.

## Run

Use Python 3.10+ with `openpyxl` (the repository supplies this dependency).

```bash
python evaluate.py gold_output.xlsx
python evaluate.py /path/to/submission.xlsx
python verify_reference.py
```

The verifier is offline and does not modify any delivered file. It compares both workbooks with an independently embedded transcription of the official PDF's headcounts and percentage panel. It does not import the evaluator. The case runs standalone with the commands above. For repository integration, add a catalog record using the case identity, source, operation, structure, split and path fields in metadata, then run the repository's acceptance command.

## Source and independence

[Official U.S. Department of Education ERIC PDF](https://files.eric.ed.gov/fulltext/ED601992.pdf), PDF page 286 / printed page 234. Table 303.50 uses IPEDS Spring 2018 Fall Enrollment data and was prepared October 2018. The report's page iv states the public-domain policy. All 462 published percentages were recalculated from integer counts with zero discrepancies; every integer marginal also reconciled exactly. The original PDF SHA-256 and precise selection are in metadata.

The main NCES download host returned HTTP 503 during construction; the successful download came directly from the Department's official ERIC repository. The target keeps the published values and real uneven-depth hierarchy. The input is a deliberately redesigned count extract; it is not a claim that NCES published this input workbook.

## Limits

This is a review candidate. L4 follows the repository's operation/structure rubric, not a measured model success rate. No real-agent trial or completed maintainer review is claimed. Original source assets, screenshots, mutation fixtures and logs are kept outside the eight-file case directory.
