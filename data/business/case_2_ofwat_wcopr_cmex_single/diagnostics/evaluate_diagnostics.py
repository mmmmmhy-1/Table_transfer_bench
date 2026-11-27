#!/usr/bin/env python3
"""Independent check of supplementary diagnostic XLSX outputs.
Usage: python diagnostics/evaluate_diagnostics.py rank|join|oracle|oracle_input PATH_TO_WORKBOOK.xlsx
This does not replace the main case evaluator.
"""
from __future__ import annotations
import sys,json
from pathlib import Path
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parent.parent
EXPECTED={
 "rank": ["Company","Actual Score 2025-26","Current Rank 2025-26"],
 "join": ["Company","Actual Score 2025-26","Prior Rank 2024-25"],
 "oracle": ["Company","Actual Score 2025-26","Prior Rank 2024-25","Current Rank 2025-26","Rank Change"],
 "oracle_input": ["Company","Actual Score 2025-26","Prior Rank 2024-25","Current Rank 2025-26"],
}
SHEETS={"rank":"Current Ranking","join":"Matched Prior Ranks","oracle":"Rank Changes","oracle_input":"Rank Inputs"}

def source():
 w=load_workbook(ROOT/'input.xlsx',data_only=True)
 if 'Source Data' in w.sheetnames:
  s=w['Source Data']
  raw=[(s.cell(i,2).value,s.cell(i,3).value,s.cell(i,4).value) for i in range(7,24)]
 else:
  s=w['Current Scores'];h=w['2024-25 Ranking']
  pairs=[(h.cell(i,1).value,h.cell(i,2).value) for i in range(4,21)]
  d=dict(pairs)
  assert len(d)==len(pairs)==17
  raw=[(s.cell(i,2).value,s.cell(i,3).value,d.get(s.cell(i,2).value)) for i in range(4,21)]
  assert set(d)=={v[0] for v in raw}
 assert len(raw)==17 and len({v[0] for v in raw})==17
 return [(name,score,prior,1+sum(s2>score for _,s2,_ in raw)) for name,score,prior in raw]

def close(a,b):
 return type(a) in (int,float) and type(b) in (int,float) and abs(a-b)<1e-10

def assess(mode,candidate):
 issues=[]
 try:
  expected=source()
  b=load_workbook(candidate,data_only=True)
  if b.sheetnames != [SHEETS[mode]]:issues.append('Worksheet names/sheet count do not match')
  if issues:return {"passed":False,"issues":issues}
  w=b.active
  if w.max_row != 18 or w.max_column != len(EXPECTED[mode]):issues.append('Incorrect row/column count')
  if [w.cell(1,j).value for j in range(1,len(EXPECTED[mode])+1)]!=EXPECTED[mode]:issues.append('Header mismatch')
  for i,(name,score,prior,rank) in enumerate(expected,2):
   if mode=='rank': goal=(name,score,rank)
   elif mode=='join': goal=(name,score,prior)
   elif mode=='oracle_input':goal=(name,score,prior,rank)
   else:goal=(name,score,prior,rank,prior-rank)
   for j,actual in enumerate(goal,1):
    val=w.cell(i,j).value
    if not ((isinstance(actual,str) and actual==val) or (not isinstance(actual,str) and close(val,actual))):
     issues.append(f'Wrong value in row {i} column {j}')
 except Exception as e:issues.append(f'Cannot validate: {e}')
 return {"passed":not issues,"issues":issues,"mode":mode,"candidate":str(candidate)}

if __name__=='__main__':
 if len(sys.argv)!=3 or sys.argv[1] not in EXPECTED:raise SystemExit('usage: evaluate_diagnostics.py rank|join|oracle|oracle_input candidate.xlsx')
 result=assess(sys.argv[1],Path(sys.argv[2]));print(json.dumps(result,ensure_ascii=False,indent=2));sys.exit(0 if result['passed'] else 1)
