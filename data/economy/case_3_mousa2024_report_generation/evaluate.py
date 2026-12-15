import json
import sys
from pathlib import Path

from scripts.evaluate_structured_report import evaluate_report

CASE = Path(__file__).resolve().parent


def evaluate(path):
    contract = json.loads((CASE / "gold_canonical.json").read_text(encoding="utf-8"))
    return evaluate_report(path, contract)


if __name__ == "__main__":
    result = evaluate(sys.argv[1])
    print(json.dumps(result, ensure_ascii=False))
    raise SystemExit(1 - result["hard_task_success"])
