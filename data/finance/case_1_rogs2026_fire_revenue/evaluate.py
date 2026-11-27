#!/usr/bin/env python3
"""Independent, source-grounded evaluator for RoGS 2026 Table 9A.1 V2.2 OP1/OP2/OP7.
Reads only input.xlsx and submitted workbook, never the reference Gold.
"""
import argparse
import json
import math
import re
from pathlib import Path
from openpyxl import load_workbook

HERE=Path(__file__).resolve().parent
SRC=HERE/'input.xlsx'
YR=re.compile(r'^20\d{2}-\d{2}$')
JURS=('NSW','Vic','Qld','WA','SA','Tas','ACT','NT','Aust')
OFFSETS=(2,3,4,5,7,8,9,10,11,12,13,14,16,17,18,19,20,21)
LABELS=('Australian','State and territory','Local','Total government grants','On insurance companies','On property owners','Total levies','User charges','Miscellaneous revenue','Indirect government funding','Total revenue','Revenue per person','Government grants','Levies','User charges','Miscellaneous revenue','Indirect government funds','Total')
UNITS=('$m',)*11+('$',)+('%',)*6
GROUPS=((3,6,'government grants'),(7,9,'levies'),(10,12,'other sources'),(15,20,'revenue composition'))
NOTES_ROWS=(224,226,227,228,229,230,232)


def read_expected():
    src=load_workbook(SRC,read_only=False,data_only=True).active
    years=[]
    for row in src.iter_rows():
        if len(row)>0 and isinstance(row[0].value,str) and YR.fullmatch(row[0].value):
            years.append((row[0].row,row[0].value))
    assert len(years)==10,'Unexpected source year count'
    result={}
    for base,year in years:
        for off,label,unit in zip(OFFSETS,LABELS,UNITS):
            name=src.cell(base+off,3).value or src.cell(base+off,2).value
            assert name==label,(year,base,off,name,label)
            assert src.cell(base+off,12).value==unit,(year,base,off,unit)
        for c,jur in zip(range(13,22),JURS):
            result[(year,jur)]=[src.cell(base+off,c).value for off in OFFSETS]
    notes=[]
    for r in NOTES_ROWS:
        text=src.cell(r,5 if r==232 else 3).value
        assert isinstance(text,str)
        notes.append(text)
    return result,notes


def scaled_pct_format(fmt):
    # A percent sign inside quotes or preceded by \\ is a *literal display* sign.
    no_quotes=re.sub(r'"[^"]*"','',fmt or '')
    no_escapes=re.sub(r'\\.', '',no_quotes)
    return '%' in no_escapes


def check(output):
    problems=[]
    try:
        gold_notes,source_notes=read_expected()
        values=load_workbook(output,data_only=True,read_only=False)
        formulas=load_workbook(output,data_only=False,read_only=False)
    except Exception as e:return {'pass':False,'errors':[f'Workbook load / source error: {e}']}
    expected_sheets={'Revenue Panel','Source Notes'}
    if set(values.sheetnames)!=expected_sheets:
        problems.append(f'Expected worksheets {sorted(expected_sheets)}, got {values.sheetnames}')
    if 'Revenue Panel' not in values.sheetnames:
        return {'pass':False,'errors':problems}
    ws=values['Revenue Panel'];fw=formulas['Revenue Panel']
    # Header may begin after a user-supplied title, so avoid hidden A3 hard requirement.
    h=None
    for r in range(1,min(ws.max_row,25)):
        if str(ws.cell(r,1).value or '').strip().lower()=='financial year' and str(ws.cell(r,2).value or '').strip().lower()=='jurisdiction':
            h=r;break
    if h is None:problems.append('Missing two-level header with Financial Year and Jurisdiction');h=3
    if ws.max_column!=21:problems.append(f'Expected 21 semantic columns, got {ws.max_column}')
    if not any(x.min_row==h and x.max_row==h and x.min_col==3 and x.max_col==6 for x in fw.merged_cells.ranges):
        problems.append('Government grants group missing a true merged column header')
    for a,b,g in GROUPS:
        cell=ws.cell(h,a)
        if g not in str(cell.value or '').lower():problems.append(f'Wrong or missing parent header for {g} at column {a}')
        if not any(x.min_row==h and x.max_row==h and x.min_col==a and x.max_col==b for x in fw.merged_cells.ranges):
            problems.append(f'Missing semantic merged parent group {g} ({a}:{b})')
    for col,label in enumerate(LABELS,start=3):
        found=str(ws.cell(h if col in (13,14) else h+1,col).value or '').strip().lower()
        if label.lower() not in found and not (col==13 and 'total revenue' in found) and not (col==14 and 'revenue per person' in found):
            problems.append(f'Missing column label at {col}: expected {label!r}, found {found!r}')
    if 'total revenue' not in str(ws.cell(h,21).value or '').lower() or 'yoy' not in str(ws.cell(h,21).value or '').lower():
        problems.append('Missing YoY header (Total revenue YoY)')
    # Non-data rows are ignored only before the semantic header, not among records.
    data=[]
    for rr in range(h+2,ws.max_row+1):
        fy=ws.cell(rr,1).value
        jur=ws.cell(rr,2).value
        if fy is None and jur is None and all(ws.cell(rr,c).value is None for c in range(3,22)):
            continue
        data.append((rr,fy,jur))
    expected_order=[(fy,jur) for fy in sorted({fy for fy,jur in gold_notes}) for jur in JURS]
    actual_order=[(fy,jur) for r,fy,jur in data]
    if actual_order!=expected_order:
        problems.append('Incorrect row identity/order/coverage: require chronological fiscal years and original jurisdiction order, no extra/missing rows')
    seen=set()
    for rr,fy,jur in data:
        key=(fy,jur)
        if key not in gold_notes:
            problems.append(f'Unknown year-jurisdiction row {key!r}')
            continue
        if key in seen:problems.append(f'Duplicate key {key!r}')
        seen.add(key)
        expected=gold_notes[key]
        for i,old in enumerate(expected):
            cc=3+i
            got=ws.cell(rr,cc).value
            if old=='..':
                if got!='..':problems.append(f'{ws.cell(rr,cc).coordinate}: Not applicable marker must remain literal ..')
            elif not isinstance(got,(int,float)) or isinstance(got,bool) or not math.isclose(float(got),float(old),rel_tol=1e-12,abs_tol=1e-9):
                problems.append(f'{ws.cell(rr,cc).coordinate}: source value changed ({got!r} != {old!r})')
            if cc in range(15,21) and old!='..':
                fmt=fw.cell(rr,cc).number_format
                if '%' not in fmt or scaled_pct_format(fmt):
                    problems.append(f'{ws.cell(rr,cc).coordinate}: source percent must display literal percent sign without applying Excel x100 scaling')
        yy=int(str(fy)[:4]);prev=f'{yy-1}-{yy%100:02}'
        oldrow=gold_notes.get((prev,jur))
        current=expected[10]
        previous=oldrow[10] if oldrow else None
        answer= float(current)/float(previous)-1 if isinstance(current,(int,float)) and isinstance(previous,(int,float)) and previous!=0 else None
        got=ws.cell(rr,21).value
        if answer is None:
            if got not in (None,''):problems.append(f'U{rr}: earliest year/invalid denominator YoY must be blank')
        else:
            if isinstance(got,(int,float)) and not isinstance(got,bool):
                if not math.isclose(float(got),answer,abs_tol=1e-10,rel_tol=1e-10):problems.append(f'U{rr}: YoY differs from same-jurisdiction source totals')
            elif got is None and fw.cell(rr,21).data_type=='f':
                # The value can be correct in uncalculated openpyxl output only if it uses a safe, exact source-to-source reference formula.
                f=str(fw.cell(rr,21).value or '').upper().replace('$','').replace(' ','')
                prior_row=next((pr for pr,py,pj in data if (py,pj)==(prev,jur)),None)
                legal=(f'=IFERROR(M{rr}/M{prior_row}-1,"")',f'=M{rr}/M{prior_row}-1')
                if f not in legal:problems.append(f'U{rr}: uncached formula not in supported safe-reference subset; provide evaluated numeric value or cached result')
            else:problems.append(f'U{rr}: YoY must be a numeric fraction or a supported correct Excel formula')
            ufmt=fw.cell(rr,21).number_format
            if '%' not in re.sub(r'"[^"]*"','',ufmt) or not scaled_pct_format(ufmt):
                problems.append(f'U{rr}: derived YoY must be a standard scaled Excel percent display')
    if set(gold_notes)!=seen:problems.append(f'Missing {len(set(gold_notes)-seen)} source records')
    if 'Source Notes' in values.sheetnames:
        all_notes={str(c.value) for row in values['Source Notes'].iter_rows() for c in row if c.value is not None}
        for note in source_notes:
            if note not in all_notes:problems.append('Required source footnote/caveat/source citation text missing')
    return {'pass':not problems,'errors':problems[:35], 'n_errors':len(problems), 'observed_rows':len(data),'expected_rows':len(gold_notes)}



def evaluate(candidate):
    """Return the benchmark runner's common score contract."""
    try:
        result = check(candidate)
    except Exception as exc:
        return {'hard_task_success': 0, 'errors': [str(exc) or type(exc).__name__]}
    return {**result, 'hard_task_success': int(result['pass']),
            'errors': result.get('errors', result.get('issues', []))}

if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('submission');args=ap.parse_args()
    result=check(Path(args.submission))
    print(json.dumps(result,ensure_ascii=False,indent=2))
    raise SystemExit(0 if result['pass'] else 1)
