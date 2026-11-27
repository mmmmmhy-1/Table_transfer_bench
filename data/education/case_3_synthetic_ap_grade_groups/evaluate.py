#!/usr/bin/env python3
"""Validate AP 2025 grade-group output against original Input, not against Gold XLSX.

Only the declared business constraints are checked. Valid cached formula cells and hard-coded
numbers can both pass; formulas without cached results need a safe recalc before evaluation.
"""
import json,sys,re,math
from pathlib import Path
from decimal import Decimal, getcontext
import openpyxl
getcontext().prec=42
ROOT=Path(__file__).resolve().parent
SOURCE=ROOT/'input.xlsx'
HEADERS=['Student Group','Count 5','Count 4','Count 3','Count 2','Count 1',
         'Published Share 5','Published Share 4','Published Share 3','Published Share 2','Published Share 1',
         'Published Total Count','Published Share Sum','Published 3+ Rate','Published Mean',
         'Calculated 3+ Count','Calculated 3+ Rate','Rate Difference (pp)']
COORDS=[(5,'A','G','M','P'),(5,'W','Y','AA','AB'),(15,'A','H','N','Q'),(15,'W','Y','AA','AB'),(25,'A','H','N','Q'),(25,'W','Y','AA','AB'),(35,'B','I','O','R')]

def decimal_pct(c):
    value=c.value
    if isinstance(value,str):
        t=value.strip().replace(',',''); return Decimal(t[:-1].strip())/100 if t.endswith('%') else Decimal(t)/100
    if isinstance(value,(int,float)) and not isinstance(value,bool):
        num=Decimal(str(value));return num if '%' in c.number_format else num/100
    raise ValueError('Unsupported source percentage at '+c.coordinate)

def independently_expected():
    ws=openpyxl.load_workbook(SOURCE,data_only=True).active
    out=[]
    for base,tag,numcol,pctcol,extras in COORDS:
        label=ws[f'{tag}{base}'].value
        nums=[];pcts=[]
        for off,grade in enumerate([5,4,3,2,1],2):
            if str(ws[f'{tag}{base+off}'].value)!=str(grade):raise AssertionError('Unexpected score grade')
            nums.append(int(ws[f'{numcol}{base+off}'].value))
            pcts.append(decimal_pct(ws[f'{pctcol}{base+off}']))
        total=int(ws[f'{numcol}{base+7}'].value)
        if sum(nums)!=total:raise AssertionError('Original group total mismatch')
        overall_pct=decimal_pct(ws[f'{pctcol}{base+7}'])
        reported=decimal_pct(ws[f'{extras}{base+4}'])
        text=str(ws[f'{extras}{base+7}'].value)
        match=re.fullmatch(r'\(Mean\s+(\d+(?:\.\d+)?)\)',text.strip(),re.IGNORECASE)
        if not match:raise AssertionError('Original mean is not recognized')
        mean=Decimal(match.group(1));count3=sum(nums[:3]);calc=Decimal(count3)/Decimal(total)
        row=[label]+nums+pcts+[total,overall_pct,reported,mean,count3,calc,(reported-calc)*100]
        out.append(row)
    for j in range(1,6):
        if out[6][j]!=sum(out[k][j] for k in range(6)):
            raise AssertionError('Overall group mismatch at score '+str(j))
    return out

def score(path):
    errors=[]
    if not Path(path).exists():return dict(hard_task_success=0,errors=['Output file missing'])
    try:wbv=openpyxl.load_workbook(path,data_only=True);wbf=openpyxl.load_workbook(path,data_only=False)
    except Exception as e:return dict(hard_task_success=0,errors=['Cannot load XLSX: '+str(e)])
    if len(wbv.sheetnames)!=1:errors.append('Exactly one result worksheet required')
    ws=wbv.active;wf=wbf.active
    hr=None
    for row in ws.iter_rows(min_row=1,max_row=min(ws.max_row,22)):
        if any(c.value=='Student Group' for c in row):
            if hr is not None:errors.append('Repeated header row')
            else:hr=row[0].row
    if hr is None:return dict(hard_task_success=0,errors=errors+['Student Group header missing'])
    actual_headers=[ws.cell(hr,j).value for j in range(1,19)]
    if actual_headers!=HEADERS:errors.append('Column names or order differ from required contract')
    exp=independently_expected()
    found=[]
    for k in range(7):
        r=hr+k+1
        if r>ws.max_row:errors.append('Missing required data record '+str(k));break
        found.append([ws.cell(r,j).value for j in range(1,19)])
    expected_labels=[row[0] for row in exp]
    actual_labels=[row[0] for row in found]
    if actual_labels!=expected_labels:errors.append('Group name/order mismatch or missing/duplicate group')
    for idx,expected in enumerate(exp):
        if idx>=len(found):break
        actual=found[idx]
        for j in range(1,18):
            av=actual[j];ev=expected[j];col=j+1;coordinate=ws.cell(hr+idx+1,col).coordinate
            if j==0:
                if av!=ev:errors.append(f'{coordinate}: incorrect Student Group')
                continue
            if isinstance(av,bool) or not isinstance(av,(int,float)):
                errors.append(f'{coordinate}: expected real numeric value with cached result (not a string or uncached formula)')
                continue
            delta=abs(Decimal(str(av))-Decimal(str(ev)))
            if delta>Decimal('0.000000001'):
                errors.append(f'{coordinate}: value mismatch (expected {str(ev)[:32]})')
            if col in list(range(2,7))+[12,16] and Decimal(str(av))!=Decimal(str(av)).to_integral_value():
                errors.append(f'{coordinate}: count must be integer-valued')
            if col in list(range(7,12))+[13,14,17] and '%' not in wf[coordinate].number_format:
                errors.append(f'{coordinate}: rates must display as real Excel percentage (fraction + percentage number format)')
    # Guard against extra nonempty data rows masquerading as groups. Footer text is allowed.
    for r in range(hr+8,ws.max_row+1):
        a=ws.cell(r,1).value
        if a in expected_labels:errors.append(f'Extra duplicated group in row {r}')
        if any(isinstance(ws.cell(r,c).value,(int,float)) for c in range(2,19)):
            errors.append(f'Unexpected numeric data beyond last required group at row {r}')
            break
    return dict(hard_task_success=int(not errors),source_groups=7,checked_cells=len(found)*18,errors=errors[:30])



def evaluate(candidate):
    """Return the benchmark runner's common score contract."""
    try:
        result = score(candidate)
    except Exception as exc:
        return {'hard_task_success': 0, 'errors': [str(exc) or type(exc).__name__]}
    return {**result, 'hard_task_success': int(result['hard_task_success']),
            'errors': result.get('errors', result.get('issues', []))}

if __name__=='__main__':
    p=sys.argv[1] if len(sys.argv)>1 else str(ROOT/'gold_output.xlsx')
    result=score(p);print(json.dumps(result,ensure_ascii=False,indent=2));sys.exit(0 if result['hard_task_success'] else 1)
