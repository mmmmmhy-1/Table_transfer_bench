"""Score a structured report with named blocks and task-specific note and hierarchy checks."""
from openpyxl import load_workbook

from scripts.table_block_eval import evaluate_blocks


def evaluate_report(path, contract):
    try:
        errors = evaluate_blocks(path, contract)
        if not errors:
            book = load_workbook(path, keep_links=False)
            try:
                sheet = book.active
                spec = contract["sheets"][0]
                final_block = spec["blocks"][-1]
                end_anchor = next(cell for row in sheet for cell in row if cell.value == final_block["title"])
                end_row = end_anchor.row + final_block["height"] - 1
                notes = {sheet.cell(i, end_anchor.column).value for i in range(end_row + 1, sheet.max_row + 1)}
                if missing := set(contract["required_notes"]) - notes:
                    errors.append(f"Missing source notes: {sorted(missing)}")
                if indentation := contract.get("indentation"):
                    actual = [sheet.cell(row, end_anchor.column).alignment.indent
                              for row in range(end_anchor.row + 4, end_anchor.row + 4 + len(indentation))]
                    if actual != indentation:
                        errors.append("Industry row indentation does not encode the expected hierarchy")
            finally:
                book.close()
    except Exception as error:
        errors = [f"Cannot read or evaluate report: {error}"]
    return {"hard_task_success": int(not errors), "success": not errors, "errors": errors[:30]}
