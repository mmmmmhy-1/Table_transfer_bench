"""Independent reference audit: OOXML + exact fractions, never evaluator math."""
from __future__ import annotations

import argparse
from collections import Counter
from fractions import Fraction
import hashlib
import importlib.util
import io
import json
import math
from pathlib import Path
import posixpath
import re
import sys
import tempfile
import urllib.error
import urllib.request
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED


BASE = Path(__file__).resolve().parent
X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"x": X, "r": R}
T = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
O = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"


def address(row, col):
    name = ""
    while col:
        col, part = divmod(col - 1, 26)
        name = chr(65 + part) + name
    return name + str(row)


def position(address_text):
    letters, row = re.fullmatch(r"\$?([A-Z]+)\$?([1-9][0-9]*)", address_text).groups()
    col = 0
    for letter in letters:
        col = col * 26 + ord(letter) - 64
    return int(row), col


def xlsx_tables(path):
    """Read worksheet cell values and caches directly from the zipped XML."""
    with ZipFile(path) as archive:
        names = set(archive.namelist())
        strings = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            strings = ["".join(item.itertext()) for item in root.findall("x:si", NS)]
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {item.attrib["Id"]: item.attrib["Target"] for item in relationships}
        result = {}
        for sheet in workbook.findall("x:sheets/x:sheet", NS):
            target = targets[sheet.attrib["{" + R + "}id"]]
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
            root = ET.fromstring(archive.read(target))
            cells, formulas = {}, {}
            for cell in root.findall("x:sheetData/x:row/x:c", NS):
                location = position(cell.attrib["r"])
                value = cell.find("x:v", NS)
                raw = value.text if value is not None else None
                cell_type = cell.get("t", "n")
                if cell_type == "s":
                    parsed = strings[int(raw)] if raw is not None else None
                elif cell_type == "inlineStr":
                    inline = cell.find("x:is", NS)
                    parsed = "".join(inline.itertext()) if inline is not None else None
                elif cell_type == "b":
                    parsed = raw == "1"
                elif cell_type in ("str", "e", "d"):
                    parsed = raw
                else:
                    parsed = Fraction(raw) if raw is not None and raw != "" else None
                cells[location] = parsed
                formula = cell.find("x:f", NS)
                if formula is not None:
                    formulas[location] = formula.text
            result[sheet.attrib["name"]] = {
                "cells": cells, "formulas": formulas,
                "merges": {item.attrib["ref"] for item in root.findall("x:mergeCells/x:mergeCell", NS)},
                "state": sheet.get("state", "visible"), "part": target,
            }
        return result


def read_input():
    tables = xlsx_tables(BASE / "input.xlsx")
    assert list(tables) == ["Freight matrices"], "Input worksheet changed"
    table = tables["Freight matrices"]
    assert not table["formulas"], "Input must not carry computed answers"
    cells = table["cells"]
    codes = [cells[7, col] for col in range(4, 19)]
    assert len(set(codes)) == 15
    assert [cells[29, col] for col in range(4, 19)] == codes
    assert [cells[row, 3] for row in range(8, 23)] == codes
    assert [cells[row, 3] for row in range(30, 45)] == codes
    assert "rows = origin, columns = destination" in cells[3, 1]
    assert "rows = destination, columns = origin" in cells[25, 1]
    labels = {cells[row, 3]: cells[row, 2] for row in range(8, 23)}
    # The second table is transposed. This XML-based parser is independent of
    # the evaluator's label locator and Decimal-based derivation.
    lifted = {(origin, destination): cells[8 + i, 4 + j]
              for i, origin in enumerate(codes) for j, destination in enumerate(codes)}
    moved = {(origin, destination): cells[30 + j, 4 + i]
             for i, origin in enumerate(codes) for j, destination in enumerate(codes)}
    assert len(lifted) == len(moved) == 225 and lifted.keys() == moved.keys()
    assert all(type(v) is Fraction or v in ("[u]", "[low]") for v in [*lifted.values(), *moved.values()])
    return codes, labels, lifted, moved


def independent_answer(codes, labels, lifted, moved):
    children = {
        "E92000001": codes[:9],
        "K03000001": codes[:9] + ["W92000004", "S92000003"],
        "K02000001": codes[:9] + ["W92000004", "S92000003", "N92000002"],
    }
    leaf_codes = children["K02000001"]
    country = "K02000001"
    rows = []
    for geography in codes:
        q = [lifted[geography, geography], lifted[geography, country] - lifted[geography, geography],
             lifted[country, geography] - lifted[geography, geography], lifted[geography, country]]
        d = [moved[geography, geography], moved[geography, country] - moved[geography, geography],
             moved[country, geography] - moved[geography, geography], moved[geography, country]]
        haul = [d[index] / q[index] if q[index] != 0 else None for index in range(3)]
        excluded = children.get(geography, [geography])
        destination = None
        quantity = None
        # Sorted scan handles ties without using the evaluator's sort key.
        for code in sorted(leaf_codes):
            observation = lifted[geography, code]
            if code in excluded or type(observation) is not Fraction:
                continue
            if quantity is None or observation > quantity:
                destination, quantity = code, observation
        share = quantity / q[1] if quantity is not None and q[1] != 0 else None
        rows.append([labels[geography], geography, *q, *d, *haul, destination, quantity, share])
    return rows


def check_official(source_bytes, codes, lifted, moved, metadata):
    digest = hashlib.sha256(source_bytes).hexdigest()
    assert digest == metadata["source"]["source_sha256"], "Official ODS bytes differ from the recorded snapshot"
    with ZipFile(io.BytesIO(source_bytes)) as archive:
        root = ET.fromstring(archive.read("content.xml"))
    expected = {"RFS0122_GoodsLifted": lifted, "RFS0122_GoodsMoved": moved}
    compared = 0
    for table in root.iter("{" + T + "}table"):
        name = table.get("{" + T + "}name")
        if name not in expected:
            continue
        extracted = []
        for row in table.findall("{" + T + "}table-row"):
            values = []
            for cell in row:
                scalar = cell.get("{" + O + "}value")
                text = " ".join("".join(paragraph.itertext()) for paragraph in cell.findall("{" + TEXT + "}p"))
                amount = Fraction(scalar) if scalar is not None else text or None
                repeated = int(cell.get("{" + T + "}number-columns-repeated", "1"))
                values.extend([amount] * min(repeated, 16))
                if len(values) >= 16:
                    break
            extracted.append(values)
        assert [value.rsplit(": ", 1)[1] for value in extracted[7][1:16]] == codes
        for i, origin in enumerate(codes):
            for j, destination in enumerate(codes):
                assert extracted[8 + i][j + 1] == expected[name][origin, destination], (name, origin, destination)
                compared += 1
    assert compared == 450
    return compared


def verify_gold(rows):
    tables = xlsx_tables(BASE / "gold_output.xlsx")
    assert list(tables) == ["Boundary freight"] and tables["Boundary freight"]["state"] == "visible"
    sheet = tables["Boundary freight"]
    cells = sheet["cells"]
    formula_cells = sheet["formulas"]
    header = {
        "A1": "Area", "B1": "Area code", "C1": "Goods lifted (million tonnes)",
        "G1": "Goods moved (million tonne-km)", "K1": "Average haul (km)",
        "N1": "Largest disclosed external destination", "C2": "Within scope", "D2": "Cross-boundary",
        "F2": "Origin total", "G2": "Within scope", "H2": "Cross-boundary", "J2": "Origin total",
        "K2": "Within scope", "L2": "Cross-boundary", "N2": "Destination code",
        "O2": "Goods lifted (million tonnes)", "P2": "Share of outbound (%)", "D3": "Outbound",
        "E3": "Inbound", "H3": "Outbound", "I3": "Inbound", "L3": "Outbound", "M3": "Inbound",
    }
    merges = {"A1:A3", "B1:B3", "C1:F1", "G1:J1", "K1:M1", "N1:P1", "C2:C3", "D2:E2",
              "F2:F3", "G2:G3", "H2:I2", "J2:J3", "K2:K3", "L2:M2", "N2:N3", "O2:O3", "P2:P3"}
    assert sheet["merges"] == merges, "Semantic merged header structure differs"
    for row in range(1, 4):
        for col in range(1, 17):
            assert cells.get((row, col)) == header.get(address(row, col)), "Gold header mismatch"
    checked = 0
    counts = Counter()
    for i, row in enumerate(rows, 4):
        for col, expected in enumerate(row, 1):
            actual = cells.get((i, col))
            counts["numeric" if type(expected) is Fraction else "blank" if expected is None else "text"] += 1
            if type(expected) is Fraction:
                assert type(actual) is Fraction and math.isclose(float(actual), float(expected), rel_tol=1e-10, abs_tol=1e-8), (address(i, col), actual, expected)
            else:
                assert actual == expected and type(actual) is type(expected), (address(i, col), actual, expected)
            checked += 1
    for (row, col), value in cells.items():
        assert value is None or (1 <= row <= 18 and 1 <= col <= 16), "Extra reference content"

    # Gold uses only direct same-row arithmetic, checked independently of the
    # general formula parser used by the submission evaluator.
    required = {}
    for row, record in enumerate(rows, 4):
        required[row, 4] = f"F{row}-C{row}"
        required[row, 8] = f"J{row}-G{row}"
        required[row, 11] = f"G{row}/C{row}"
        if record[3] != 0:
            required[row, 12] = f"H{row}/D{row}"
        if record[4] != 0:
            required[row, 13] = f"I{row}/E{row}"
        if record[13] is not None:
            required[row, 16] = f"O{row}/D{row}"
    assert formula_cells == required, "Reference formulas differ from the declared direct arithmetic"
    for location, formula in formula_cells.items():
        left, operator, right = re.fullmatch(r"([A-Z]+[1-9][0-9]*)([-/])([A-Z]+[1-9][0-9]*)", formula).groups()
        a, b = cells[position(left)], cells[position(right)]
        exact = a - b if operator == "-" else a / b
        assert math.isclose(float(cells[location]), float(exact), rel_tol=1e-10, abs_tol=1e-8), "Stale Gold formula cache"
    assert counts == {"numeric": 189, "text": 43, "blank": 8}
    return {"data_cells": checked, "data_counts": dict(counts), "formula_caches": len(formula_cells), "header_merges": len(merges)}


def regression_tests():
    """Exercise the packaged evaluator; mutate XML without authoring a workbook."""
    sys.dont_write_bytecode = True
    specification = importlib.util.spec_from_file_location("transport_evaluate", BASE / "evaluate.py")
    evaluator = importlib.util.module_from_spec(specification)
    specification.loader.exec_module(evaluator)
    source = BASE / "gold_output.xlsx"
    source_table = xlsx_tables(source)["Boundary freight"]
    part = source_table["part"]
    mutations = []

    def set_cell(root, cell_address, value, kind="n", formula=None):
        cell = root.find(f"x:sheetData/x:row/x:c[@r='{cell_address}']", NS)
        if cell is None:
            row_number, _ = position(cell_address)
            row = root.find(f"x:sheetData/x:row[@r='{row_number}']", NS)
            if row is None:
                row = ET.SubElement(root.find("x:sheetData", NS), "{" + X + "}row", {"r": str(row_number)})
            cell = ET.SubElement(row, "{" + X + "}c", {"r": cell_address})
        for child in list(cell):
            cell.remove(child)
        cell.set("t", kind)
        if formula is not None:
            ET.SubElement(cell, "{" + X + "}f").text = formula.lstrip("=")
        if value is not None:
            if kind == "inlineStr":
                item = ET.SubElement(cell, "{" + X + "}is")
                ET.SubElement(item, "{" + X + "}t").text = str(value)
            else:
                ET.SubElement(cell, "{" + X + "}v").text = str(value)

    def scalar(name, cell, value, expected=0, kind="n", formula=None):
        mutations.append((name, expected, lambda root: set_cell(root, cell, value, kind, formula)))

    scalar("wrong directed tonne-km", "H5", 10672)
    scalar("double-counted aggregate", "F5", 685)
    scalar("aggregate destination", "N14", "E92000001", kind="inlineStr")
    scalar("wrong tie resolution", "N14", "E12000009", kind="inlineStr")
    scalar("wrong denominator", "P5", "0.0747126436781609")
    scalar("zero replaces undefined haul", "L18", 0)
    scalar("zero replaces low-marker destination", "O16", 0)
    scalar("numeric text", "C4", "35", kind="inlineStr")
    scalar("boolean numeric", "D16", 1, kind="b")
    scalar("extra right content", "Q4", "extra", kind="inlineStr")
    scalar("extra bottom content", "A19", "extra", kind="inlineStr")
    scalar("duplicate anchor", "R20", "Area", kind="inlineStr")
    scalar("bad Excel underscore", "D4", 16, formula="1_6")
    scalar("bad Excel comment", "D4", 16, formula="16#comment")
    scalar("bad external formula", "D4", 16, formula="'other'!F4-C4")
    scalar("header reference", "D4", 16, formula="SUM(F1,F4,-C4)")
    scalar("stale cache", "D4", 999, formula="F4-C4")
    scalar("valid numeric constant", "D4", 16, expected=1)
    scalar("valid parentheses", "D4", 16, expected=1, formula="(F4-C4)")
    scalar("valid same-sheet refs", "D4", 16, expected=1, formula="'Boundary freight'!$F$4-'Boundary freight'!$C$4")
    scalar("valid SUM", "D4", 16, expected=1, formula="SUM(F4,-C4)")
    scalar("valid ROUND", "D4", 16, expected=1, formula="ROUND((F4-C4),10)")
    scalar("valid percent literal", "D4", 16, expected=1, formula="1600%")

    def unmerge(root):
        group = root.find("x:mergeCells", NS)
        item = next(item for item in group if item.get("ref") == "D2:E2")
        group.remove(item)
    mutations.append(("broken parent merge", 0, unmerge))

    def far_blank_style(root):
        set_cell(root, "XFD1048576", None)
        cell = root.find("x:sheetData/x:row/x:c[@r='XFD1048576']", NS)
        cell.set("s", "1")
        dimension = root.find("x:dimension", NS)
        if dimension is not None:
            dimension.set("ref", "A1:XFD1048576")
    mutations.append(("style-only far corner", 1, far_blank_style))

    def identity_merge(root):
        ET.SubElement(root.find("x:mergeCells", NS), "{" + X + "}mergeCell", {"ref": "A4"})
    mutations.append(("harmless one-cell merge", 1, identity_merge))

    def hidden_column_group(root):
        columns = root.find("x:cols", NS)
        if columns is None:
            columns = ET.SubElement(root, "{" + X + "}cols")
        ET.SubElement(columns, "{" + X + "}col", {"min": "3", "max": "16", "hidden": "1", "width": "12", "customWidth": "1"})
    mutations.append(("hidden data column group", 0, hidden_column_group))

    def translate(root):
        def shifted(text):
            row, col = position(text.replace("$", ""))
            return address(row + 2, col + 2)
        for row in root.findall("x:sheetData/x:row", NS):
            row.set("r", str(int(row.get("r")) + 2))
            for cell in row.findall("x:c", NS):
                cell.set("r", shifted(cell.get("r")))
                formula = cell.find("x:f", NS)
                if formula is not None:
                    formula.text = re.sub(r"\$?[A-Z]+\$?[1-9][0-9]*", lambda match: shifted(match.group()), formula.text)
        for merge in root.findall("x:mergeCells/x:mergeCell", NS):
            merge.set("ref", ":".join(shifted(item) for item in merge.get("ref").split(":")))
        dimension = root.find("x:dimension", NS)
        if dimension is not None:
            dimension.set("ref", "C3:R20")
    mutations.append(("translated block C3", 1, translate))

    failures = []
    checks = [{"name": "Gold accepted", "expected": 1, "actual": evaluator.evaluate(source)["hard_task_success"]},
              {"name": "Raw input rejected", "expected": 0, "actual": evaluator.evaluate(BASE / "input.xlsx")["hard_task_success"]}]
    with tempfile.TemporaryDirectory(prefix="rfs0122_review_") as folder:
        for index, (name, expected, mutate) in enumerate(mutations):
            output = Path(folder) / (str(index) + ".xlsx")
            with ZipFile(source) as original, ZipFile(output, "w", ZIP_DEFLATED) as destination:
                for info in original.infolist():
                    data = original.read(info.filename)
                    if info.filename == part:
                        root = ET.fromstring(data)
                        mutate(root)
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    destination.writestr(info, data)
            result = evaluator.evaluate(output)
            checks.append({"name": name, "expected": expected, "actual": result["hard_task_success"]})
            if result["hard_task_success"] != expected:
                failures.append({"name": name, "result": result})
    failures.extend(item for item in checks[:2] if item["expected"] != item["actual"])
    assert not failures, json.dumps(failures, ensure_ascii=False)
    return checks


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--official", type=Path, help="Reconcile all 450 observations against the official downloaded ODS")
    parser.add_argument("--online", action="store_true", help="Download the recorded official ODS in memory and verify it")
    parser.add_argument("--self-test", action="store_true", help="Run evaluator acceptance and rejection regressions in a temporary directory")
    args = parser.parse_args()
    metadata = json.loads((BASE / "metadata.json").read_text(encoding="utf-8"))
    hashes = {filename: hashlib.sha256((BASE / filename).read_bytes()).hexdigest()
              for filename in ("input.xlsx", "gold_output.xlsx")}
    assert hashes["input.xlsx"] == metadata["integration"]["input_sha256"], "Input hash mismatch"
    assert hashes["gold_output.xlsx"] == metadata["integration"]["gold_sha256"], "Gold hash mismatch"
    assert (BASE / "instruction_guided.txt").read_bytes().endswith((BASE / "instruction.txt").read_bytes()), "Guided must end with exact Discovery text"
    codes, labels, lifted, moved = read_input()
    rows = independent_answer(codes, labels, lifted, moved)
    result = {"status": "PASS", "independent_parser": "stdlib OOXML", "independent_arithmetic": "Fraction", "paired_source_keys": 225,
              "source_observations": 450, "official_reconciliation": "not_requested", **verify_gold(rows)}
    if args.official or args.online:
        if args.official:
            source_bytes = args.official.read_bytes()
        else:
            try:
                request = urllib.request.Request(metadata["source"]["source_url"], headers={"User-Agent": "Mozilla/5.0 (benchmark source verification)"})
                with urllib.request.urlopen(request, timeout=30) as response:
                    source_bytes = response.read()
            except (urllib.error.URLError, TimeoutError, OSError) as error:
                raise SystemExit("Online verification could not download the official ODS: " + str(error) + ". Use --official with a downloaded copy; no online success is claimed.")
        result["official_reconciliation"] = check_official(source_bytes, codes, lifted, moved, metadata)
    if args.self_test:
        result["regressions"] = regression_tests()
        result["regression_count"] = len(result["regressions"])
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
