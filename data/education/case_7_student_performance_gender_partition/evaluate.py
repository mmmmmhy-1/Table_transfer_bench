"""Benchmark evaluation for the declared student-performance output blocks."""
import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parents[2]))
from scripts.table_block_eval import evaluate_student_case


def evaluate(path, expected=ROOT / 'gold_canonical.json'):
    try:
        canonical = Path(expected)
        contract = None
        if canonical.name == 'gold_canonical.json':
            metadata = json.loads((ROOT / 'metadata.json').read_text(encoding='utf-8'))
            contract = metadata['rules']['output_contract']
        return evaluate_student_case(path, canonical, contract)
    except Exception as error:
        return {'hard_task_success': 0, 'success': False, 'errors': [str(error)]}


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('submission', nargs='?', default='submission.xlsx')
    parser.add_argument('--diagnostic')
    args = parser.parse_args()
    expected = (ROOT / 'gold_canonical.json' if not args.diagnostic else
                ROOT / 'diagnostics' / (args.diagnostic + '_canonical.json'))
    result = evaluate(args.submission, expected)
    print(json.dumps(result, ensure_ascii=False))
    sys.exit(0 if result['success'] else 1)
