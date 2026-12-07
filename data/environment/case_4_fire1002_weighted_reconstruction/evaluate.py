"""Evaluate the case's declared workbook contract."""
from pathlib import Path
import json
import sys

CASE = Path(__file__).resolve().parent
sys.path.insert(0, str(CASE.parents[2]))
from scripts.december_block_eval import evaluate_import


def evaluate(path):
    return evaluate_import(CASE, path)


if __name__ == '__main__':
    result = evaluate(Path(sys.argv[1]))
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(not result['hard_task_success'])
