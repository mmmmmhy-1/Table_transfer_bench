"""Validate Gold with the evidence declared by each case."""
import argparse
from collections import Counter
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory

from benchmark.runner import ROOT, score

METHODS = {
    "source_checkpoints": ("independent", "Recalculate source facts and compare stored checkpoints."),
    "source_reconciliation": ("independent", "Recalculate final data from source with a separate implementation."),
    "reference_rebuild": ("rebuild", "Build a fresh workbook from input and score it against the original case."),
    "case_verifier": ("independent", "Run the case's separate source-to-Gold verifier."),
    "source_evaluator": ("source_evaluator", "The scorer recomputes expectations from input; no separate verification implementation."),
    "snapshot_only": ("missing", "Gold is scored against a stored reference; independent evidence is pending."),
}

REQUIRED_FILES = ("input.xlsx", "instruction.txt", "gold_output.xlsx", "evaluate.py", "metadata.json", "README.md")


def assert_gold(case, candidate):
    result = score(case, candidate)
    if not isinstance(result, dict) or type(result.get("hard_task_success")) is not int:
        raise ValueError("evaluate(path) must return a dict with integer hard_task_success")
    if result["hard_task_success"] != 1:
        raise ValueError(f"Gold rejected: {result.get('errors', result)}")


def run_reference_script(case, script_name, args, *, building):
    script = case / script_name
    if not script.resolve().is_relative_to(case.resolve()) or script.suffix != ".py" or not script.is_file():
        raise ValueError("Expected an existing Python script inside the case")
    with TemporaryDirectory(prefix="ttb-gold-") as temp:
        copy = Path(temp) / case.relative_to(ROOT)
        excluded = ("gold_output.xlsx", "gold_canonical.json") if building else ()
        shutil.copytree(case, copy, ignore=shutil.ignore_patterns("__pycache__", *excluded))
        env = dict(os.environ, PYTHONPATH=os.pathsep.join(filter(None, (str(ROOT), os.environ.get("PYTHONPATH")))))
        process = subprocess.run(
            [sys.executable, "-X", "utf8", "-B", str(copy / script.relative_to(case)), *args],
            cwd=copy, env=env, capture_output=True, text=True, encoding="utf-8", timeout=120,
        )
        if process.returncode:
            raise ValueError(f"Reference script failed:\n{(process.stdout + process.stderr)[-2400:]}")
        if building:
            assert_gold(case, copy / "gold_output.xlsx")
        else:
            return process.stdout.strip()


def verify(case, declaration):
    method = declaration["method"]
    missing = [name for name in REQUIRED_FILES if not (case / name).is_file()]
    if missing:
        raise ValueError("Missing required case files: " + ", ".join(missing))
    assert_gold(case, case / "gold_output.xlsx")
    if method == "source_checkpoints":
        from scripts.build_review_assets import derive
        payload, evidence = derive(case, adapter=declaration["adapter"])
        recorded = json.loads((case / "diagnostics/semantic_checkpoints.json").read_text(encoding="utf-8"))
        if payload != recorded["semantic_checkpoints"] or evidence != recorded["source_to_gold_evidence"]:
            raise ValueError("Source checkpoints differ from the recorded evidence")
    elif method == "source_reconciliation":
        from scripts.verify_imported_gold import verify as reconcile
        reconcile(case)
    elif method == "reference_rebuild":
        run_reference_script(case, declaration["builder"], declaration.get("args", []), building=True)
    elif method == "case_verifier":
        return run_reference_script(case, declaration["script"], declaration.get("args", []), building=False)
    elif method == "source_evaluator":
        with TemporaryDirectory(prefix="ttb-source-scorer-") as temp:
            copy = Path(temp) / case.relative_to(ROOT)
            copy.mkdir(parents=True)
            for name in ("input.xlsx", "evaluate.py"):
                shutil.copy2(case / name, copy / name)
            assert_gold(copy, case / "gold_output.xlsx")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--report", type=Path, help="Write per-case evidence as JSON.")
    parser.add_argument("--case", action="append", help="Check a catalog case ID or slug. Repeat to select more cases.")
    parser.add_argument("--require-independent", action="store_true",
                        help="Fail if a selected case only has a source-based scorer or a stored snapshot.")
    args = parser.parse_args()
    catalog = json.loads((ROOT / "data/catalog.json").read_text(encoding="utf-8"))
    selected = set(args.case or [])
    unresolved = selected - {e[key] for e in catalog["cases"] for key in ("case_id", "case_slug")}
    if unresolved:
        parser.error("Unknown catalog cases: " + ", ".join(sorted(unresolved)))
    rows = []
    for entry in catalog["cases"]:
        if selected and not selected.intersection((entry["case_id"], entry["case_slug"])):
            continue
        case = ROOT / entry["path"]
        result = {"case_id": entry["case_id"], "path": entry["path"]}
        try:
            metadata = json.loads((case / "metadata.json").read_text(encoding="utf-8"))
            declaration = metadata["gold_verification"]
            method = declaration["method"]
            coverage, default_scope = METHODS[method]
            result.update(method=method, coverage=coverage, scope=declaration.get("scope", default_scope))
            detail = verify(case, declaration)
            if detail:
                result["detail"] = detail
            result["status"] = "GAP" if coverage in ("missing", "source_evaluator") else "PASS"
            if result["status"] == "GAP":
                raise ValueError("Separate source-to-Gold evidence is required")
        except Exception as error:
            result.update(status="FAIL", error=str(error) or type(error).__name__)
        rows.append(result)
        print(f'{result["status"]:7} {case.name}: {result.get("coverage", "unknown")} '
              f'{result.get("error", "")}', flush=True)
    counts = Counter(row.get("coverage", "unknown") for row in rows)
    print(f"Gold evidence ({len(rows)} cases): {dict(counts)}", flush=True)
    if args.report:
        args.report.write_text(json.dumps({"counts": counts, "cases": rows}, indent=2, ensure_ascii=False) + "\n",
                               encoding="utf-8")
    return int(any(row["status"] == "FAIL" for row in rows))


if __name__ == "__main__":
    raise SystemExit(main())
