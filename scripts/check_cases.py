"""Run the same case acceptance checks used by GitHub Actions."""
import argparse
import os
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]

CASE_TESTS = (
    "benchmark.test_baseline",
    "benchmark.test_evaluator_contract",
    "benchmark.test_environment_layout",
    "benchmark.test_op6_contracts",
    "benchmark.test_case_standards",
    "benchmark.test_incoming_packages",
)

EXAMPLE_CHECKS = (
    ("scripts/check_public_cases.py",),
    ("data/science/case_1_realhitbench_science58/verify_package.py", "--no-write"),
    ("data/science/case_1_realhitbench_science58/test_case.py",),
    ("data/transport/case_1_dft_jts0402_2014/test_case.py",),
)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--without-docker", action="store_true",
                        help="Run all case checks except the Docker integration test.")
    parser.add_argument("--gold-report", type=Path, help="Write per-case Gold evidence as JSON.")
    parser.add_argument("--require-independent", action="store_true",
                        help="Require separate Gold evidence for every catalog case.")
    args = parser.parse_args()
    env = os.environ.copy()
    env["TTB_DOCKER_TEST"] = "0" if args.without_docker else "1"

    def run(label, command):
        print(f"\n== {label} ==", flush=True)
        subprocess.run(command, check=True, cwd=ROOT, env=env)

    python = [sys.executable, "-X", "utf8", "-B"]
    try:
        run("Catalog and annotations", [*python, "scripts/validate_annotations.py"])
        gold_command = [*python, "-m", "scripts.check_gold"]
        if args.gold_report:
            gold_command.extend(["--report", str(args.gold_report.resolve())])
        if args.require_independent:
            gold_command.append("--require-independent")
        run("Gold and source evidence", gold_command)
        if not args.without_docker:
            run("Docker test image", ["docker", "build", "-t", "ttb-agent:0.1",
                                      "-f", "benchmark/Dockerfile", "benchmark"])
        run("Case and runner regressions", [*python, "-m", "unittest", "-v", *CASE_TESTS])
        for script, *options in EXAMPLE_CHECKS:
            run(script, [*python, script, *options])
    except FileNotFoundError as error:
        print(f"Required executable unavailable: {error.filename}", file=sys.stderr)
        return 1
    except subprocess.CalledProcessError as error:
        return error.returncode
    print("\nPASS: case acceptance checks" +
          (" (Docker integration skipped)" if args.without_docker else " (including Docker integration)"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
