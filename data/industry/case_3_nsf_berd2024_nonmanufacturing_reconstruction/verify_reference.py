"""Independent offline source-fact verification for the BERD reconstruction.

The SOURCE constant is extracted from the official XLSX before either generated
workbook is authored. This module deliberately does not import evaluate.py and
does not use Gold to produce its expected facts.
"""
import argparse
import hashlib
import json
from pathlib import Path

import openpyxl

SOURCE = json.loads(r'''{
  "source_url": "https://ncses.nsf.gov/pubs/nsf27300/assets/data-tables/tables/nsf27300-tab042.xlsx",
  "source_pdf_url": "https://ncses.nsf.gov/pubs/nsf27300/assets/data-tables/tables/nsf27300-tab042.pdf",
  "source_sha256": "b1acb7f6c6c4a461af5ccd1d243d37d9f6402cf5185c532bea1389f152ed1477",
  "source_pdf_sha256": "bf321c1f181f935297f31d01e09f3c95d293df2ac9564c88014b596986611a47",
  "source_sheet": "Table 42",
  "source_header": "A4:R6",
  "source_body": "A52:R79",
  "account_codes": [
    "CO.ALL",
    "CO.OUT",
    "CO.IN",
    "OT.ALL",
    "OT.OUT",
    "OT.IN.ALL",
    "OT.IN.USG",
    "OT.IN.NUS"
  ],
  "facts": [
    {
      "source_row": 52,
      "key": "21-23,42-81",
      "parent": null,
      "sibling_order": 1,
      "label": "Nonmanufacturing industries",
      "naics": "21–23, 42–81",
      "depth": 0,
      "values": [
        330926,
        7985,
        322940,
        40386,
        3336,
        37050,
        7634,
        29416
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 53,
      "key": "21",
      "parent": "21-23,42-81",
      "sibling_order": 1,
      "label": "Mining, quarrying, oil and gas extraction, and support activities",
      "naics": "21",
      "depth": 1,
      "values": [
        1336,
        112,
        1224,
        639,
        "*",
        638,
        "*",
        638
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        "i",
        null,
        "i"
      ]
    },
    {
      "source_row": 54,
      "key": "22",
      "parent": "21-23,42-81",
      "sibling_order": 2,
      "label": "Utilities",
      "naics": "22",
      "depth": 1,
      "values": [
        1347,
        "D",
        "D",
        "D",
        "D",
        "D",
        "D",
        1
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 55,
      "key": "42",
      "parent": "21-23,42-81",
      "sibling_order": 3,
      "label": "Wholesale trade",
      "naics": "42",
      "depth": 1,
      "values": [
        "D",
        "D",
        "D",
        "D",
        "D",
        "D",
        "D",
        "D"
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 56,
      "key": "454111-12",
      "parent": "21-23,42-81",
      "sibling_order": 4,
      "label": "Electronic shopping and electronic auctions",
      "naics": "454111–12",
      "depth": 1,
      "values": [
        8406,
        508,
        7898,
        2,
        2,
        0,
        0,
        0
      ],
      "flags": [
        "i",
        "i",
        "i",
        "r",
        "r",
        null,
        null,
        null
      ]
    },
    {
      "source_row": 57,
      "key": "48-49",
      "parent": "21-23,42-81",
      "sibling_order": 5,
      "label": "Transportation and warehousing",
      "naics": "48–49",
      "depth": 1,
      "values": [
        "D",
        "D",
        "D",
        "D",
        "D",
        "D",
        "D",
        2
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 58,
      "key": "51",
      "parent": "21-23,42-81",
      "sibling_order": 6,
      "label": "Information",
      "naics": "51",
      "depth": 1,
      "values": [
        230865,
        4012,
        226853,
        1335,
        13,
        1322,
        60,
        1262
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 59,
      "key": "511",
      "parent": "51",
      "sibling_order": 1,
      "label": "Publishing",
      "naics": "511",
      "depth": 2,
      "values": [
        64527,
        1442,
        63085,
        "D",
        "D",
        511,
        3,
        508
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 60,
      "key": "5111",
      "parent": "511",
      "sibling_order": 1,
      "label": "Newspaper, periodical, book, and directory publishers",
      "naics": "5111",
      "depth": 3,
      "values": [
        499,
        11,
        489,
        0,
        0,
        0,
        0,
        0
      ],
      "flags": [
        "i",
        null,
        "i",
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 61,
      "key": "5112",
      "parent": "511",
      "sibling_order": 2,
      "label": "Software publishers",
      "naics": "5112",
      "depth": 3,
      "values": [
        64028,
        1431,
        62597,
        "D",
        "D",
        511,
        3,
        508
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 62,
      "key": "517",
      "parent": "51",
      "sibling_order": 2,
      "label": "Telecommunications",
      "naics": "517",
      "depth": 2,
      "values": [
        3871,
        "D",
        "D",
        "D",
        "D",
        "D",
        3,
        "D"
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 63,
      "key": "518",
      "parent": "51",
      "sibling_order": 3,
      "label": "Data processing, hosting, and related services",
      "naics": "518",
      "depth": 2,
      "values": [
        58367,
        350,
        58017,
        759,
        4,
        755,
        53,
        702
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 64,
      "key": "OTHER51",
      "parent": "51",
      "sibling_order": 4,
      "label": "Other information",
      "naics": "other 51",
      "depth": 2,
      "values": [
        104101,
        "D",
        "D",
        "D",
        "D",
        "D",
        0,
        "D"
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 65,
      "key": "52",
      "parent": "21-23,42-81",
      "sibling_order": 7,
      "label": "Finance and insurance",
      "naics": "52",
      "depth": 1,
      "values": [
        26301,
        938,
        25362,
        101,
        0,
        101,
        0,
        101
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 66,
      "key": "53",
      "parent": "21-23,42-81",
      "sibling_order": 8,
      "label": "Real estate and rental and leasing",
      "naics": "53",
      "depth": 1,
      "values": [
        2753,
        3,
        2750,
        0,
        0,
        0,
        0,
        0
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 67,
      "key": "533",
      "parent": "53",
      "sibling_order": 1,
      "label": "Lessors of nonfinancial intangible assets (except copyrighted works)",
      "naics": "533",
      "depth": 2,
      "values": [
        24,
        "*",
        23,
        0,
        0,
        0,
        0,
        0
      ],
      "flags": [
        null,
        "i",
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 68,
      "key": "OTHER53",
      "parent": "53",
      "sibling_order": 2,
      "label": "Other real estate and rental and leasing",
      "naics": "other 53",
      "depth": 2,
      "values": [
        2730,
        3,
        2727,
        0,
        0,
        0,
        0,
        0
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 69,
      "key": "54",
      "parent": "21-23,42-81",
      "sibling_order": 9,
      "label": "Professional, scientific, and technical services",
      "naics": "54",
      "depth": 1,
      "values": [
        41208,
        1074,
        40134,
        37409,
        2994,
        34415,
        7297,
        27118
      ],
      "flags": [
        null,
        null,
        null,
        null,
        "i",
        null,
        null,
        null
      ]
    },
    {
      "source_row": 70,
      "key": "5413",
      "parent": "54",
      "sibling_order": 1,
      "label": "Architectural, engineering, and related services",
      "naics": "5413",
      "depth": 2,
      "values": [
        3437,
        198,
        3240,
        737,
        83,
        654,
        404,
        249
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 71,
      "key": "5415",
      "parent": "54",
      "sibling_order": 2,
      "label": "Computer systems design and related services",
      "naics": "5415",
      "depth": 2,
      "values": [
        22860,
        507,
        22353,
        4646,
        235,
        4411,
        1115,
        3295
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 72,
      "key": "5417",
      "parent": "54",
      "sibling_order": 3,
      "label": "Scientific research and development services",
      "naics": "5417",
      "depth": 2,
      "values": [
        5968,
        263,
        5705,
        30852,
        2615,
        28237,
        4933,
        23304
      ],
      "flags": [
        null,
        null,
        null,
        null,
        "i",
        null,
        null,
        null
      ]
    },
    {
      "source_row": 73,
      "key": "541713",
      "parent": "5417",
      "sibling_order": 1,
      "label": "Research and development in nanotechnology",
      "naics": "541713",
      "depth": 3,
      "values": [
        445,
        11,
        434,
        126,
        11,
        115,
        75,
        39
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 74,
      "key": "541714",
      "parent": "5417",
      "sibling_order": 2,
      "label": "Research and development in biotechnology (except nanobiotechnology)",
      "naics": "541714",
      "depth": 3,
      "values": [
        1307,
        103,
        1204,
        5625,
        77,
        5547,
        641,
        4906
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 75,
      "key": "541715",
      "parent": "5417",
      "sibling_order": 3,
      "label": "Research and development in the physical, engineering, and life sciences (except nanotechnology and biotechnology)",
      "naics": "541715",
      "depth": 3,
      "values": [
        4208,
        148,
        4060,
        24398,
        2526,
        21872,
        3542,
        18330
      ],
      "flags": [
        null,
        null,
        null,
        "i",
        "i",
        "i",
        null,
        "i"
      ]
    },
    {
      "source_row": 76,
      "key": "541720",
      "parent": "5417",
      "sibling_order": 4,
      "label": "Research and development in the social sciences and humanities",
      "naics": "541720",
      "depth": 3,
      "values": [
        9,
        "*",
        8,
        704,
        1,
        704,
        675,
        29
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 77,
      "key": "OTHER54",
      "parent": "54",
      "sibling_order": 4,
      "label": "Other professional, scientific, and technical services",
      "naics": "other 54",
      "depth": 2,
      "values": [
        8943,
        107,
        8835,
        1174,
        60,
        1113,
        844,
        269
      ],
      "flags": [
        null,
        null,
        "i",
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 78,
      "key": "621-23",
      "parent": "21-23,42-81",
      "sibling_order": 10,
      "label": "Health care services",
      "naics": "621–23",
      "depth": 1,
      "values": [
        1975,
        87,
        1888,
        164,
        32,
        131,
        "*",
        131
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    },
    {
      "source_row": 79,
      "key": "OTHER_NONMFG",
      "parent": "21-23,42-81",
      "sibling_order": 11,
      "label": "Other nonmanufacturing",
      "naics": "23, 44–45 (excluding 454111–12), 55–56, 624, 71–72, 81",
      "depth": 1,
      "values": [
        3702,
        123,
        3579,
        69,
        20,
        49,
        "D",
        "D"
      ],
      "flags": [
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null
      ]
    }
  ],
  "source_footnotes": {
    "*": "amount < $500,000",
    "D": "data withheld to avoid disclosing operations of individual companies",
    "i": "more than 50% of the estimate is a combination of imputation and reweighting to account for nonresponse",
    "r": "relative standard error is more than 50%"
  }
}''')

BASE = Path(__file__).resolve().parent
EXPECTED_ACCOUNTS = {
    'CO.ALL': ('Company', 'All', 'All'),
    'CO.OUT': ('Company', 'Others', 'All'),
    'CO.IN': ('Company', 'Company', 'All'),
    'OT.ALL': ('Others', 'All', 'All'),
    'OT.OUT': ('Others', 'Others', 'All'),
    'OT.IN.ALL': ('Others', 'Company', 'All'),
    'OT.IN.USG': ('Others', 'Company', 'U.S. government'),
    'OT.IN.NUS': ('Others', 'Company', 'Non-U.S. government sources'),
}
HEADER_CELLS = {
    (0, 0): 'Industry and company size', (0, 1): 'NAICS code',
    (0, 2): 'Paid for by the company', (0, 8): 'Paid for by others',
    (1, 8): 'Total',
    (1, 10): 'R&D performed by others (subcontracted or passed-through R&D costs)',
    (1, 12): 'R&D performed by the company',
    (2, 2): 'Total',
    (2, 4): 'R&D performed by others (purchased and collaborative R&D)',
    (2, 6): 'R&D performed by the company', (2, 12): 'Total',
    (2, 14): 'Paid for by the U.S. government',
    (2, 16): 'Paid for by non-U.S. government sources',
}
HEADER_MERGES = {(1, 1, 1, 3), (2, 1, 2, 3), (3, 1, 8, 2), (9, 1, 18, 1),
                 (9, 2, 10, 3), (11, 2, 12, 3), (13, 2, 18, 2),
                 (3, 3, 4, 3), (5, 3, 6, 3), (7, 3, 8, 3),
                 (13, 3, 14, 3), (15, 3, 16, 3), (17, 3, 18, 3)}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def verify():
    metadata = json.loads((BASE / 'metadata.json').read_text(encoding='utf-8'))
    pinned = metadata['integration']['artifact_sha256']
    for filename in ('input.xlsx', 'gold_output.xlsx'):
        require(sha(BASE / filename) == pinned[filename], 'Artifact hash mismatch: ' + filename)
    require(metadata['source']['source_sha256'] == SOURCE['source_sha256'], 'Source hash metadata mismatch')
    discovery = (BASE / 'instruction.txt').read_bytes()
    guided = (BASE / 'instruction_guided.txt').read_bytes()
    require(guided.endswith(discovery) and guided != discovery, 'Guided must prepend hints to exact Discovery')

    inp = openpyxl.load_workbook(BASE / 'input.xlsx', data_only=False)
    require(inp.sheetnames == ['Amounts', 'Reference'], 'Unexpected input worksheets')
    am, ref = inp['Amounts'], inp['Reference']
    account_positions = {am.cell(5, col).value: col for col in range(2, 10)}
    require(set(account_positions) == set(SOURCE['account_codes']), 'Wrong input account set')
    records = {am.cell(row, 1).value: row for row in range(6, 34)}
    require(set(records) == {f['key'] for f in SOURCE['facts']}, 'Wrong matrix industry keys')
    for fact in SOURCE['facts']:
        row = records[fact['key']]
        for j, account in enumerate(SOURCE['account_codes']):
            actual = am.cell(row, account_positions[account]).value
            original = fact['values'][j]
            expected = original * 1000 if isinstance(original, int) else original
            require(type(actual) in (int, float) if isinstance(expected, int) else isinstance(actual, str),
                    'Invalid matrix type for ' + fact['key'] + '/' + account)
            require(actual == expected, 'Matrix/source mismatch for ' + fact['key'] + '/' + account)
    directory = {ref.cell(row, 1).value: [ref.cell(row, col).value for col in range(1, 6)]
                 for row in range(5, 33)}
    require(set(directory) == set(records), 'Directory key coverage mismatch')
    for fact in SOURCE['facts']:
        require(directory[fact['key']] == [fact['key'], fact['parent'], fact['sibling_order'], fact['label'], fact['naics']],
                'Directory/source mismatch for ' + fact['key'])
    accounts = {ref.cell(row, 7).value: tuple(ref.cell(row, col).value for col in range(8, 11))
                for row in range(5, 13)}
    require(accounts == EXPECTED_ACCOUNTS, 'Account register mismatch')
    qualities = {(ref.cell(row, 7).value, ref.cell(row, 8).value): ref.cell(row, 9).value for row in range(15, 32)}
    expected_qualities = {(f['key'], SOURCE['account_codes'][j]): mark
                          for f in SOURCE['facts'] for j, mark in enumerate(f['flags']) if mark is not None}
    require(qualities == expected_qualities, 'Quality/source mismatch')

    gold = openpyxl.load_workbook(BASE / 'gold_output.xlsx', data_only=False)
    require(gold.sheetnames == ['Domestic R&D'], 'Unexpected Gold worksheets')
    report = gold.active
    require(report.sheet_state == 'visible', 'Gold worksheet is hidden')
    anchors = [c for c in report._cells.values() if c.value == 'Industry and company size']
    require(len(anchors) == 1, 'Gold anchor count mismatch')
    anchor = anchors[0]
    ar, ac = anchor.row, anchor.column
    for rr in range(3):
        for cc in range(18):
            require(report.cell(ar + rr, ac + cc).value == HEADER_CELLS.get((rr, cc)), 'Gold/source header mismatch')
    actual_merges = {(m.min_col - ac + 1, m.min_row - ar + 1, m.max_col - ac + 1, m.max_row - ar + 1)
                     for m in report.merged_cells.ranges if (m.min_col, m.min_row) != (m.max_col, m.max_row)}
    require(actual_merges == HEADER_MERGES, 'Gold/source semantic merge mismatch')
    for i, fact in enumerate(SOURCE['facts']):
        row = ar + 3 + i
        label = report.cell(row, ac)
        leading = len(label.value) - len(label.value.lstrip(' ')) if isinstance(label.value, str) else -1
        depth = (leading / 2) + (label.alignment.indent or 0)
        require(label.value.strip() == fact['label'] and depth == fact['depth'], 'Gold industry tree mismatch')
        require(report.cell(row, ac + 1).value == fact['naics'], 'Gold NAICS mismatch')
        for j, value in enumerate(fact['values']):
            require(report.cell(row, ac + 2 + j * 2).value == value, 'Gold/source estimate mismatch')
            require(report.cell(row, ac + 3 + j * 2).value == fact['flags'][j], 'Gold/source qualifier mismatch')
    end_row = ar + 2 + len(SOURCE['facts'])
    require(all(c.value is None or (ar <= c.row <= end_row and ac <= c.column <= ac + 17)
                for c in report._cells.values()), 'Unexpected Gold content outside report')
    return {'verified': True, 'official_source_sha256': SOURCE['source_sha256'], 'source_rows': len(SOURCE['facts']),
            'source_estimate_cells': 224, 'numeric_estimates': 180, 'withheld': 39, 'below_threshold': 5,
            'quality_flags': 17, 'blank_quality_slots': 207, 'independent_of_evaluator': True}


def verify_original(path):
    require(sha(path) == SOURCE['source_sha256'], 'Downloaded official source SHA-256 mismatch')
    source = openpyxl.load_workbook(path, data_only=True)['Table 42']
    for fact in SOURCE['facts']:
        r = fact['source_row']
        require(source.cell(r, 1).value == fact['label'], 'Original industry label mismatch')
        require(source.cell(r, 1).alignment.indent - 1 == fact['depth'], 'Original industry depth mismatch')
        original_naics = source.cell(r, 2).value
        if isinstance(original_naics, (int, float)):
            original_naics = str(int(original_naics))
        require(original_naics == fact['naics'], 'Original NAICS mismatch')
        for j in range(8):
            require(source.cell(r, 3 + j * 2).value == fact['values'][j], 'Original estimate mismatch')
            flag = (source.cell(r, 4 + j * 2).value or '').strip() or None
            require(flag == fact['flags'][j], 'Original quality mismatch')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Optional original official Table 42 XLSX')
    args = parser.parse_args()
    try:
        result = verify()
        if args.source:
            verify_original(args.source)
            result['official_original_file_checked'] = True
        print(json.dumps(result, ensure_ascii=False, indent=2))
    except Exception as exc:
        print(json.dumps({'verified': False, 'error': str(exc)}, ensure_ascii=False, indent=2))
        raise SystemExit(1)
