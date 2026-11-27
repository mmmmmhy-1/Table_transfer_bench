"""Source-grounded OP4-only and correct-intermediate-to-remainder diagnostics."""
from pathlib import Path
import argparse
import importlib.util
import json
import math
import re

from openpyxl import load_workbook

HERE=Path(__file__).resolve().parent
CASE=HERE.parent


def evaluate_factors(path):
    errors=[]
    try:
        source=load_workbook(CASE/'input.xlsx',data_only=False)
        candidate=load_workbook(path,data_only=False)
        assert candidate.sheetnames==source.sheetnames,'Original worksheet identity changed'
        original=source.active;actual=candidate.active
        populated=[c for c in actual._cells.values() if c.value is not None]
        assert (max(c.row for c in populated),max(c.column for c in populated))==(14,16),'Unexpected records or fields'
        assert {str(m) for m in original.merged_cells.ranges}=={str(m) for m in actual.merged_cells.ranges if m.size['rows']*m.size['columns']>1},'Original semantic header structure changed'
        for r in range(1,15):
            for c in range(1,15):
                want=original.cell(r,c).value;value=actual.cell(r,c).value
                if type(want) in (int,float):
                    assert type(value) in (int,float) and math.isclose(want,value,abs_tol=1e-12,rel_tol=1e-14),(r,c,'source numeric fact changed')
                else:assert want==value,(r,c,'source identity/text changed')
        assert actual['O4'].value=='TNF Treatment' and actual['P4'].value=='siRNA Target'
        aliases={'DC-siRNA':'None','DC+CtrlsiRNA':'Control','DC+Runx1siRNA':'Runx1','DC+Runx3siRNA':'Runx3','DC+Runx1+3siRNA':'Runx1 + Runx3'}
        for r in range(5,15):
            text=re.sub(r'\s+','',original.cell(r,2).value)
            match=re.fullmatch(r'(.+)([+-])TNF',text)
            assert actual.cell(r,15).value==('Yes' if match[2]=='+' else 'No'),f'Wrong TNF factor at source row {r}'
            assert actual.cell(r,16).value==aliases[match[1]],f'Wrong target at source row {r}'
        assert all(actual.cell(r,c).value is None for r in (1,2,3) for c in (15,16))
        source.close();candidate.close()
    except Exception as exc:errors.append(str(exc) or type(exc).__name__)
    return {'hard_task_success':int(not errors),'errors':errors}


def evaluate_oracle(path):
    spec=importlib.util.spec_from_file_location('science58_final_checker',CASE/'evaluate.py')
    module=importlib.util.module_from_spec(spec);spec.loader.exec_module(module)
    return module.evaluate(path)


if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('submission',type=Path)
    parser.add_argument('--task',choices=['factors','oracle'],default='factors')
    args=parser.parse_args()
    result=(evaluate_factors if args.task=='factors' else evaluate_oracle)(args.submission)
    print(json.dumps(result,ensure_ascii=False,indent=2))
    raise SystemExit(0 if result['hard_task_success'] else 1)
