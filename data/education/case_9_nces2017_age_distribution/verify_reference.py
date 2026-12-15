"""Independent official NCES/IPEDS table snapshot verifier.
The source is public-domain Table 303.50, Digest 2018, page 234.
Source percentage cells were extracted from the published PDF independently
of the input-to-answer computation. No source file download is needed at runtime.
"""
import json

OFFICIAL = json.loads(r'''
{
  "url": "https://files.eric.ed.gov/fulltext/ED601992.pdf",
  "pdf_sha256": "4187519c38bcc85ab0016cd4d8aae7111a66bd256873b261401feeab352001eb",
  "pdf_page_number": 286,
  "printed_page_number": 234,
  "leaf_paths": [
    [
      "Undergraduate",
      "Public",
      "4-year"
    ],
    [
      "Undergraduate",
      "Public",
      "2-year"
    ],
    [
      "Undergraduate",
      "Private nonprofit",
      "4-year"
    ],
    [
      "Undergraduate",
      "Private nonprofit",
      "2-year"
    ],
    [
      "Undergraduate",
      "Private for-profit",
      "4-year"
    ],
    [
      "Undergraduate",
      "Private for-profit",
      "2-year"
    ],
    [
      "Postbaccalaureate",
      "Public"
    ],
    [
      "Postbaccalaureate",
      "Private nonprofit"
    ],
    [
      "Postbaccalaureate",
      "Private for-profit"
    ]
  ],
  "column_paths": [
    [
      "Undergraduate",
      "Total"
    ],
    [
      "Undergraduate",
      "Public",
      "Total"
    ],
    [
      "Undergraduate",
      "Public",
      "4-year"
    ],
    [
      "Undergraduate",
      "Public",
      "2-year"
    ],
    [
      "Undergraduate",
      "Private nonprofit",
      "Total"
    ],
    [
      "Undergraduate",
      "Private nonprofit",
      "4-year"
    ],
    [
      "Undergraduate",
      "Private nonprofit",
      "2-year"
    ],
    [
      "Undergraduate",
      "Private for-profit",
      "Total"
    ],
    [
      "Undergraduate",
      "Private for-profit",
      "4-year"
    ],
    [
      "Undergraduate",
      "Private for-profit",
      "2-year"
    ],
    [
      "Postbaccalaureate",
      "Total"
    ],
    [
      "Postbaccalaureate",
      "Public"
    ],
    [
      "Postbaccalaureate",
      "Private nonprofit"
    ],
    [
      "Postbaccalaureate",
      "Private for-profit"
    ]
  ],
  "leaf_counts": {
    "Full-time": [
      [
        "Under 18",
        [
          103439,
          81229,
          33495,
          266,
          1052,
          1087,
          18,
          28,
          1
        ]
      ],
      [
        "18 and 19",
        [
          1981161,
          830009,
          823198,
          6833,
          31598,
          20999,
          404,
          405,
          18
        ]
      ],
      [
        "20 and 21",
        [
          1921933,
          433528,
          808612,
          4709,
          41208,
          24496,
          17969,
          14457,
          336
        ]
      ],
      [
        "22 to 24",
        [
          926697,
          236373,
          287792,
          5814,
          53351,
          29846,
          285767,
          235523,
          7778
        ]
      ],
      [
        "25 to 29",
        [
          320767,
          194463,
          116648,
          8132,
          85274,
          35862,
          302645,
          286497,
          22859
        ]
      ],
      [
        "30 to 34",
        [
          112576,
          95638,
          64320,
          5068,
          63177,
          20877,
          107172,
          103883,
          19316
        ]
      ],
      [
        "35 to 39",
        [
          57328,
          57056,
          45511,
          3488,
          44432,
          13891,
          46241,
          53207,
          17788
        ]
      ],
      [
        "40 to 49",
        [
          51968,
          57962,
          52825,
          4297,
          47086,
          14828,
          37517,
          57618,
          26540
        ]
      ],
      [
        "50 to 64",
        [
          18734,
          25458,
          21547,
          2257,
          17549,
          6244,
          13449,
          27963,
          15609
        ]
      ],
      [
        "65 and over",
        [
          1022,
          2274,
          776,
          178,
          623,
          303,
          752,
          1909,
          1142
        ]
      ],
      [
        "Age unknown",
        [
          2845,
          3595,
          3531,
          48,
          613,
          869,
          84,
          1451,
          293
        ]
      ]
    ],
    "Part-time": [
      [
        "Under 18",
        [
          273843,
          670169,
          62751,
          393,
          2525,
          25,
          24,
          72,
          2
        ]
      ],
      [
        "18 and 19",
        [
          191226,
          523660,
          29488,
          368,
          5126,
          891,
          44,
          117,
          10
        ]
      ],
      [
        "20 and 21",
        [
          250095,
          527205,
          32874,
          709,
          12968,
          1867,
          1769,
          1656,
          125
        ]
      ],
      [
        "22 to 24",
        [
          368754,
          531854,
          67898,
          1230,
          29725,
          3137,
          73083,
          53548,
          5102
        ]
      ],
      [
        "25 to 29",
        [
          309675,
          511568,
          83577,
          1527,
          58284,
          4098,
          189623,
          137121,
          23766
        ]
      ],
      [
        "30 to 34",
        [
          170278,
          294478,
          64356,
          975,
          50140,
          2607,
          127758,
          92128,
          25675
        ]
      ],
      [
        "35 to 39",
        [
          115176,
          201575,
          53377,
          700,
          39374,
          1713,
          88678,
          68221,
          24575
        ]
      ],
      [
        "40 to 49",
        [
          133120,
          242432,
          70791,
          850,
          47382,
          1988,
          108867,
          92761,
          39344
        ]
      ],
      [
        "50 to 64",
        [
          69946,
          147470,
          38162,
          471,
          22152,
          1166,
          52746,
          53809,
          24424
        ]
      ],
      [
        "65 and over",
        [
          12320,
          31646,
          3435,
          37,
          842,
          43,
          4261,
          3811,
          1663
        ]
      ],
      [
        "Age unknown",
        [
          1372,
          7036,
          3663,
          40,
          990,
          53,
          331,
          3275,
          239
        ]
      ]
    ]
  },
  "published_percentages": [
    [
      "All students",
      [
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0
      ]
    ],
    [
      "Under 18",
      [
        7.4,
        8.6,
        5.1,
        13.2,
        3.4,
        3.5,
        1.4,
        0.6,
        0.5,
        0.6,
        "#",
        "#",
        "#",
        "#"
      ]
    ],
    [
      "18 and 19",
      [
        26.6,
        26.9,
        29.4,
        23.8,
        30.6,
        30.9,
        14.9,
        7.0,
        5.6,
        11.8,
        "#",
        "#",
        "#",
        "#"
      ]
    ],
    [
      "20 and 21",
      [
        24.3,
        23.9,
        29.4,
        16.9,
        30.1,
        30.5,
        11.2,
        9.6,
        8.3,
        14.2,
        1.2,
        1.4,
        1.3,
        0.2
      ]
    ],
    [
      "22 to 24",
      [
        15.2,
        15.8,
        17.5,
        13.5,
        12.9,
        12.9,
        14.6,
        13.8,
        12.7,
        17.7,
        22.0,
        24.6,
        22.5,
        5.0
      ]
    ],
    [
      "25 to 29",
      [
        10.3,
        10.2,
        8.5,
        12.4,
        7.5,
        7.3,
        20.0,
        21.9,
        22.0,
        21.5,
        32.1,
        33.7,
        33.0,
        18.2
      ]
    ],
    [
      "30 to 34",
      [
        5.6,
        5.1,
        3.8,
        6.8,
        4.8,
        4.7,
        12.5,
        16.3,
        17.3,
        12.6,
        15.9,
        16.1,
        15.3,
        17.6
      ]
    ],
    [
      "35 to 39",
      [
        3.8,
        3.3,
        2.3,
        4.5,
        3.7,
        3.6,
        8.7,
        11.8,
        12.8,
        8.4,
        10.0,
        9.2,
        9.5,
        16.5
      ]
    ],
    [
      "40 to 49",
      [
        4.3,
        3.7,
        2.5,
        5.3,
        4.6,
        4.5,
        10.7,
        13.3,
        14.4,
        9.0,
        12.1,
        10.0,
        11.7,
        25.7
      ]
    ],
    [
      "50 to 64",
      [
        2.2,
        2.0,
        1.2,
        3.0,
        2.2,
        2.2,
        5.6,
        5.6,
        6.1,
        4.0,
        6.3,
        4.5,
        6.4,
        15.6
      ]
    ],
    [
      "65 and over",
      [
        0.3,
        0.4,
        0.2,
        0.6,
        0.2,
        0.2,
        0.4,
        0.2,
        0.2,
        0.2,
        0.5,
        0.3,
        0.4,
        1.1
      ]
    ],
    [
      "Full-time",
      [
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0
      ]
    ],
    [
      "Under 18",
      [
        2.1,
        2.5,
        1.9,
        4.0,
        1.5,
        1.5,
        0.6,
        0.4,
        0.3,
        0.6,
        "#",
        "#",
        "#",
        "#"
      ]
    ],
    [
      "18 and 19",
      [
        35.7,
        37.4,
        36.0,
        41.2,
        36.2,
        36.5,
        16.6,
        9.5,
        8.2,
        12.5,
        "#",
        "#",
        0.1,
        "#"
      ]
    ],
    [
      "20 and 21",
      [
        31.2,
        31.4,
        35.0,
        21.5,
        35.4,
        35.9,
        11.5,
        11.9,
        10.7,
        14.5,
        1.9,
        2.2,
        1.8,
        0.3
      ]
    ],
    [
      "22 to 24",
      [
        14.9,
        15.5,
        16.9,
        11.7,
        12.8,
        12.8,
        14.2,
        15.0,
        13.8,
        17.7,
        31.0,
        35.2,
        30.1,
        7.0
      ]
    ],
    [
      "25 to 29",
      [
        7.3,
        6.9,
        5.8,
        9.7,
        5.4,
        5.2,
        19.8,
        21.9,
        22.1,
        21.3,
        35.9,
        37.3,
        36.7,
        20.5
      ]
    ],
    [
      "30 to 34",
      [
        3.5,
        2.8,
        2.0,
        4.7,
        3.0,
        2.9,
        12.3,
        15.2,
        16.4,
        12.4,
        13.5,
        13.2,
        13.3,
        17.3
      ]
    ],
    [
      "35 to 39",
      [
        2.1,
        1.5,
        1.0,
        2.8,
        2.1,
        2.0,
        8.5,
        10.5,
        11.5,
        8.2,
        6.9,
        5.7,
        6.8,
        16.0
      ]
    ],
    [
      "40 to 49",
      [
        2.2,
        1.5,
        0.9,
        2.9,
        2.5,
        2.3,
        10.5,
        11.2,
        12.2,
        8.8,
        7.1,
        4.6,
        7.4,
        23.8
      ]
    ],
    [
      "50 to 64",
      [
        0.9,
        0.6,
        0.3,
        1.3,
        1.0,
        1.0,
        5.5,
        4.3,
        4.6,
        3.7,
        3.3,
        1.7,
        3.6,
        14.0
      ]
    ],
    [
      "65 and over",
      [
        "#",
        "#",
        "#",
        0.1,
        "#",
        "#",
        0.4,
        0.2,
        0.2,
        0.2,
        0.2,
        0.1,
        0.2,
        1.0
      ]
    ],
    [
      "Part-time",
      [
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0,
        100.0
      ]
    ],
    [
      "Under 18",
      [
        15.8,
        16.9,
        14.5,
        18.2,
        12.3,
        12.4,
        5.4,
        0.9,
        0.9,
        0.1,
        "#",
        "#",
        "#",
        "#"
      ]
    ],
    [
      "18 and 19",
      [
        11.8,
        12.8,
        10.1,
        14.2,
        5.8,
        5.8,
        5.1,
        2.1,
        1.9,
        5.1,
        "#",
        "#",
        "#",
        "#"
      ]
    ],
    [
      "20 and 21",
      [
        12.9,
        13.9,
        13.2,
        14.3,
        6.5,
        6.5,
        9.8,
        5.2,
        4.8,
        10.6,
        0.3,
        0.3,
        0.3,
        0.1
      ]
    ],
    [
      "22 to 24",
      [
        15.7,
        16.2,
        19.5,
        14.4,
        13.4,
        13.4,
        16.9,
        11.5,
        11.1,
        17.9,
        10.2,
        11.3,
        10.6,
        3.5
      ]
    ],
    [
      "25 to 29",
      [
        15.2,
        14.7,
        16.3,
        13.9,
        16.6,
        16.5,
        21.0,
        21.8,
        21.7,
        23.4,
        27.1,
        29.3,
        27.2,
        16.4
      ]
    ],
    [
      "30 to 34",
      [
        9.1,
        8.3,
        9.0,
        8.0,
        12.7,
        12.7,
        13.4,
        18.4,
        18.7,
        14.9,
        19.0,
        19.8,
        18.3,
        17.7
      ]
    ],
    [
      "35 to 39",
      [
        6.5,
        5.7,
        6.1,
        5.5,
        10.5,
        10.5,
        9.6,
        14.4,
        14.7,
        9.8,
        14.0,
        13.7,
        13.6,
        17.0
      ]
    ],
    [
      "40 to 49",
      [
        7.8,
        6.7,
        7.0,
        6.6,
        13.9,
        14.0,
        11.7,
        17.3,
        17.6,
        11.3,
        18.6,
        16.8,
        18.4,
        27.2
      ]
    ],
    [
      "50 to 64",
      [
        4.4,
        3.9,
        3.7,
        4.0,
        7.5,
        7.5,
        6.5,
        8.2,
        8.2,
        6.6,
        10.1,
        8.2,
        10.7,
        16.9
      ]
    ],
    [
      "65 and over",
      [
        0.8,
        0.8,
        0.7,
        0.9,
        0.7,
        0.7,
        0.5,
        0.3,
        0.3,
        0.2,
        0.8,
        0.7,
        0.8,
        1.1
      ]
    ]
  ]
}
''')

# The official snapshot above was extracted independently from the source PDF.
# This verifier intentionally does not import evaluate.py or its computation.
import argparse
import hashlib
import sys
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent


def key(value):
    return " ".join(value.split()).casefold() if isinstance(value, str) else value


def anchor(ws, value):
    matches = [c for c in ws._cells.values() if key(c.value) == key(value)]
    if len(matches) != 1:
        raise AssertionError(f"Nonunique anchor: {value}")
    return matches[0]


def inherited(ws, row, col):
    value = ws.cell(row, col).value
    if value is not None:
        return value
    for merged in ws.merged_cells.ranges:
        if merged.min_row <= row <= merged.max_row and merged.min_col <= col <= merged.max_col:
            return ws.cell(merged.min_row, merged.min_col).value
    return None


def verify(source_pdf=None):
    metadata = json.loads((BASE / "metadata.json").read_text(encoding="utf-8"))
    hashes = metadata["integration"]["package_workbook_sha256"]
    for filename in ("input.xlsx", "gold_output.xlsx"):
        actual = hashlib.sha256((BASE / filename).read_bytes()).hexdigest()
        assert hashes.get(filename) == actual, f"{filename} does not match its committed SHA-256"
    assert metadata["source"]["source_sha256"] == OFFICIAL["pdf_sha256"]
    if source_pdf is not None:
        assert hashlib.sha256(Path(source_pdf).read_bytes()).hexdigest() == OFFICIAL["pdf_sha256"], "Official PDF SHA-256 mismatch"
    # Verify input directly against official count cells. There is no arithmetic
    # shared with the evaluator and no dependence on the expected output.
    input_wb = load_workbook(BASE / "input.xlsx", data_only=False)
    assert input_wb.sheetnames == ["Enrollment extract"]
    ws = input_wb.active
    input_checked = 0
    for status, rows in OFFICIAL["leaf_counts"].items():
        start = anchor(ws, status)
        assert key(ws.cell(start.row + 1, start.column).value) == "age"
        for j, path in enumerate(OFFICIAL["leaf_paths"], 1):
            assert key(ws.cell(start.row + 1, start.column + j).value) == key(" ".join(path)), "Wrong input sector label"
        for dr, (age, numbers) in enumerate(rows, 2):
            assert key(ws.cell(start.row + dr, start.column).value) == key(age), "Wrong input age label"
            for dc, source_value in enumerate(numbers, 1):
                cell = ws.cell(start.row + dr, start.column + dc)
                assert cell.data_type != "f" and type(cell.value) is int, "Input source count is not an integer literal"
                assert cell.value == source_value, f"Input differs from official leaf count at {cell.coordinate}"
                input_checked += 1
    assert input_checked == 198
    input_wb.close()

    # Gold expected values are the PDF's published percentages, not a recompute
    # from the delivered input. This independently catches denominator bugs.
    gold_wb = load_workbook(BASE / "gold_output.xlsx", data_only=False)
    assert gold_wb.sheetnames == ["Age distribution"]
    ws = gold_wb.active
    start = anchor(ws, "Attendance status and age of student")
    for j, source_path in enumerate(OFFICIAL["column_paths"], 1):
        actual = []
        for dr in range(3):
            value = inherited(ws, start.row + dr, start.column + j)
            if value is not None and (not actual or key(value) != key(actual[-1])):
                actual.append(value)
        assert [key(v) for v in actual] == [key(v) for v in source_path], f"Gold header does not reproduce the official path {source_path}"
    numeric = marker = 0
    for dr, (label, official_values) in enumerate(OFFICIAL["published_percentages"], 3):
        assert key(ws.cell(start.row + dr, start.column).value) == key(label), "Gold attendance/age label differs from source"
        for dc, source_value in enumerate(official_values, 1):
            cell = ws.cell(start.row + dr, start.column + dc)
            if source_value == "#":
                assert cell.value == "#" and cell.data_type in ("s", "inlineStr"), f"Gold rounded-zero marker differs at {cell.coordinate}"
                marker += 1
            else:
                assert cell.data_type != "f" and type(cell.value) in (int, float), f"Gold is not a literal numeric reference at {cell.coordinate}"
                assert abs(cell.value - source_value) < 1e-10, f"Gold differs from official percentage at {cell.coordinate}"
                numeric += 1
    assert (numeric, marker) == (434, 28)
    gold_wb.close()
    assert (BASE / "instruction_guided.txt").read_bytes().endswith((BASE / "instruction.txt").read_bytes()), "Guided must end with complete Discovery bytes"
    return {"status": "PASS", "official_source": OFFICIAL["url"], "pdf_page": 286,
            "input_leaf_count_cells": input_checked, "published_percent_cells": numeric + marker,
            "numeric_percentages": numeric, "rounds_to_zero_markers": marker,
            "mismatches": 0, "uses_evaluator": False, "uses_gold_as_expected": False}


def main():
    parser = argparse.ArgumentParser(description="Independently compare the case with the official NCES PDF snapshot")
    parser.add_argument("--source-pdf", help="Optional downloaded official PDF; verifies its source hash")
    args = parser.parse_args()
    try:
        result = verify(args.source_pdf)
        print(json.dumps(result, indent=2))
        return 0
    except Exception as exc:
        print(json.dumps({"status": "FAIL", "error": str(exc)}, indent=2))
        return 1


if __name__ == "__main__":
    sys.exit(main())
