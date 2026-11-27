"""Local source-grounded evaluator; does not read Gold or execute submitted code."""
from pathlib import Path
import json
import sys
HERE=Path(__file__).resolve().parent
sys.path.insert(0,str(HERE.parents[2]))
from scripts.incoming_case_support import gcse_evaluate

def evaluate(candidate):
    try:return gcse_evaluate(HERE,candidate)
    except Exception as exc:return {'hard_task_success':0,'errors':[str(exc) or type(exc).__name__]}

if __name__=='__main__':
    result=evaluate(Path(sys.argv[1]) if len(sys.argv)>1 else HERE/'gold_output.xlsx')
    print(json.dumps(result,ensure_ascii=False,indent=2))
    raise SystemExit(0 if result['hard_task_success'] else 1)
