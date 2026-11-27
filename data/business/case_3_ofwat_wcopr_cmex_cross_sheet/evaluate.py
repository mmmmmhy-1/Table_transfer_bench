#!/usr/bin/env python3
"""Independent semantic checker: no color semantics; verifies explicit target statuses and attainment rows.
Run: python evaluate.py path/to/submission.xlsx
"""
from __future__ import annotations
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import json, sys, statistics, re

ROOT=Path(__file__).resolve().parent

def expected_from_input():
    wb=load_workbook(ROOT/'input.xlsx',data_only=True)
    if 'Source Data' in wb.sheetnames:
        s=wb['Source Data']; target=s['B4'].value
        rows=[(s.cell(r,2).value,s.cell(r,3).value,s.cell(r,4).value) for r in range(7,24)]
    else:
        s=wb['Current Scores']; prior=wb['2024-25 Ranking']; target=wb['Target Policy']['B3'].value
        ranks={prior.cell(r,1).value:prior.cell(r,2).value for r in range(4,21)}
        rows=[(s.cell(r,2).value,s.cell(r,3).value,ranks.get(s.cell(r,2).value)) for r in range(4,21)]
        assert len(ranks)==17 and set(ranks)=={v[0] for v in rows},'Source join incomplete'
    assert len(rows)==17 and len({v[0] for v in rows})==17
    assert sorted(x[2] for x in rows)==list(range(1,18))
    assert all(isinstance(x[1],(int,float)) and isinstance(x[2],int) for x in rows)
    assert isinstance(target,(int,float))
    return rows, target

def is_close(value, expected, tol=1e-8):
    return type(value) in (int,float) and abs(float(value)-float(expected))<=tol

def covering(ws,cell):
    return next((rg for rg in ws.merged_cells.ranges if rg.min_row<=cell.row<=rg.max_row and rg.min_col<=cell.column<=rg.max_col),None)

def val_or_supported_formula(vs,fs,coord,expected,kind,first,last,score_col,prior_col,current_col,status_col):
    v=vs[coord].value
    if kind=='status':
        if v is not None:return isinstance(v,str) and v==expected
    else:
        if v is not None:return is_close(v,expected)
    f=fs[coord].value
    if not isinstance(f,str) or not f.startswith('='):return False
    f=f.upper().replace('$','').replace(' ','').replace('\n','')
    rr=fs[coord].row
    c=lambda col,row: f'{get_column_letter(col)}{row}'
    rng=f'{c(score_col,first)}:{c(score_col,last)}'
    if kind=='rank':return f in (f'=RANK.EQ({c(score_col,rr)},{rng},0)', f'=RANK({c(score_col,rr)},{rng},0)')
    if kind=='change':return f==f'={c(prior_col,rr)}-{c(current_col,rr)}'
    if kind=='median':return f==f'=MEDIAN({rng})'
    if kind=='status':return f==f'=IF({c(score_col,rr)}>={c(score_col+1,rr)},"MET","BELOW")'
    if kind=='met_count':return f==f'=COUNTIF({c(status_col,first)}:{c(status_col,last)},"MET")'
    if kind=='below_count':return f==f'=COUNTIF({c(status_col,first)}:{c(status_col,last)},"BELOW")'
    if kind=='met_share' or kind=='below_share':return f==f'={c(score_col,rr)}/COUNTA({c(score_col-1,first)}:{c(score_col-1,last)})'
    return False

def assess(path):
    issues=[]
    def ck(ok,issue):
        if not ok:issues.append(issue)
    src,target=expected_from_input()
    try:
        wf=load_workbook(path,data_only=False)
        wv=load_workbook(path,data_only=True)
    except Exception as exc:return {'passed':False,'issues':[str(exc)]}
    ck(wf.sheetnames==['Performance'],'Exactly one Performance sheet required')
    if wf.sheetnames!=['Performance']:return {'passed':False,'issues':issues}
    s=wf.active;v=wv.active
    anchor=next((cell for row in s for cell in row if cell.value=='Company'),None)
    if not anchor:return {'passed':False,'issues':['Missing Company heading']}
    hc,hr=anchor.column,anchor.row
    def header(t,offset,span=0):
        found=[c for row in s.iter_rows(min_row=hr,max_row=min(hr+4,s.max_row)) for c in row if c.value==t and c.column==hc+offset]
        if not found:return False
        return not span or any((rg:=covering(s,c)) and (rg.max_col-rg.min_col+1)>=span for c in found)
    ck(header('Performance',1,6),'Missing six-column Performance header group')
    for t,offset,span in [('Actual',1,0),('Target',2,0),('Rank',3,3),('Score',1,2),('C-MeX Rank',3,3),('Status',6,0)]:
        ck(header(t,offset,span),f'Missing semantic header {t} at offset {offset}')
    ck(covering(s,anchor) is not None,'Company header must cover multi-level heading')
    first=next((r for r in range(hr+1,s.max_row+1) if s.cell(r,hc).value==src[0][0]),None)
    if first is None:return {'passed':False,'issues':issues+['Missing first company']}
    last=first+len(src)-1
    ck(first>=hr+3,'Header overlaps data')
    ranks={name:1+sum(vv>score for _,vv,_ in src) for name,score,_ in src}
    met=sum(score>=target for _,score,_ in src)
    for off,(name,score,prior) in enumerate(src):
        r=first+off;status='Met' if score>=target else 'Below'
        ck(s.cell(r,hc).value==name,f'Company/order mismatch at row {r}')
        ck(is_close(v.cell(r,hc+1).value,score),f'Actual score mismatch: {name}')
        ck(is_close(v.cell(r,hc+2).value,target),f'Target mismatch: {name}')
        ck(is_close(v.cell(r,hc+3).value,prior),f'Prior rank mismatch: {name}')
        for off2,ev,kind in [(4,ranks[name],'rank'),(5,prior-ranks[name],'change'),(6,status,'status')]:
            coord=f'{get_column_letter(hc+off2)}{r}'
            ck(val_or_supported_formula(v,s,coord,ev,kind,first,last,hc+1,hc+3,hc+4,hc+6),f'{kind} mismatch: {name}')
        for cc in (hc+1,hc+2):
            ck(s.cell(r,cc).number_format not in ('General','@'),f'Numeric score format missing: {name}')
    mr=last+1
    ck(s.cell(mr,hc).value=='Sector median','Missing sector median directly after company list')
    median=statistics.median(x[1] for x in src)
    co=f'{get_column_letter(hc+1)}{mr}'
    ck(val_or_supported_formula(v,s,co,median,'median',first,last,hc+1,hc+3,hc+4,hc+6),'Median value mismatch')
    ck(is_close(v.cell(mr,hc+2).value,target),'Median target incorrect')
    ck(all(s.cell(mr,cc).value in (None,'') for cc in range(hc+3,hc+7)),'Median row ranking/status must be empty')
    # Independent new-statistic records, not additional companies.
    sr=next((r for r in range(mr+1,s.max_row+1) if s.cell(r,hc).value=='Target attainment summary'),None)
    if sr is None:ck(False,'Missing Target attainment summary');return {'passed':False,'issues':issues}
    ck(s.cell(sr,hc+1).value=='Companies','Missing summary Companies field')
    ck(s.cell(sr,hc+2).value=='Share of companies','Missing summary Share field')
    for rr,label,ex_count,ck_kind,share_kind in [(sr+1,'Met target',met,'met_count','met_share'),(sr+2,'Below target',len(src)-met,'below_count','below_share')]:
        ck(s.cell(rr,hc).value==label,f'Missing summary record {label}')
        c1=f'{get_column_letter(hc+1)}{rr}'
        c2=f'{get_column_letter(hc+2)}{rr}'
        ck(val_or_supported_formula(v,s,c1,ex_count,ck_kind,first,last,hc+1,hc+3,hc+4,hc+6),f'{label} count mismatch')
        ck(val_or_supported_formula(v,s,c2,ex_count/len(src),share_kind,first,last,hc+1,hc+3,hc+4,hc+6),f'{label} share mismatch')
        ck(s.cell(rr,hc+2).number_format not in ('General','@'),f'{label} share missing numeric formatting')
    names={x[0] for x in src}
    ck(sum(s.cell(r,hc).value in names for r in range(hr+1,s.max_row+1))==len(src),'Company count/dedup mismatch')
    return {'passed':not issues,'issues':issues,'company_count':len(src),'meeting_target':met,'below_target':len(src)-met,'sector_median':median}



def evaluate(candidate):
    """Return the benchmark runner's common score contract."""
    try:
        result = assess(candidate)
    except Exception as exc:
        return {'hard_task_success': 0, 'errors': [str(exc) or type(exc).__name__]}
    return {**result, 'hard_task_success': int(result['passed']),
            'errors': result.get('errors', result.get('issues', []))}

if __name__=='__main__':
    if len(sys.argv)!=2:print('Usage: python evaluate.py submission.xlsx');sys.exit(2)
    out=assess(Path(sys.argv[1]));print(json.dumps(out,ensure_ascii=False,indent=2));sys.exit(0 if out['passed'] else 1)
