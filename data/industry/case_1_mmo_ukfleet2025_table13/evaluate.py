"""Value/structure checker. No execution of workbook code, macros or external links."""
import argparse,json,re,math,sys
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
HERE=Path(__file__).parent
C=json.loads((HERE/'gold_canonical.json').read_text(encoding='utf-8'))
REF=r'\$?[A-Z]{1,3}\$?\d+'

def check(path,base=False):
 w=load_workbook(path,data_only=False,keep_links=False);assert len(w.worksheets)==1,'Expected one worksheet';s=w.active
 # Resolve only explicit, bounded arithmetic formulas supported by this checker.
 cache={};active=set()
 def val(a):
  a=a.replace('$','');assert a not in active,'Circular reference';assert re.fullmatch(r'[A-Z]{1,3}\d+',a),'Invalid reference'
  if a in cache:return cache[a]
  cell=s[a];v=cell.value
  if cell.data_type=='f':
   active.add(a);f=v[1:].strip().upper()
   if re.fullmatch(r'SUM\((?:'+REF+r'(?::'+REF+r')?)(?:,'+REF+r'(?::'+REF+r')?)*\)',f):
    parts=f[4:-1].split(',');items=[]
    for p in parts:
     if ':' in p:
      c1,r1,c2,r2=range_boundaries(p.replace('$',''));assert (c2-c1+1)*(r2-r1+1)<=1000,'Oversized formula range'
      items.extend(val(x.coordinate) for rr in s.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2) for x in rr)
     else:items.append(val(p))
    v=sum(x for x in items if type(x) in (int,float))
   elif re.fullmatch(REF+'/'+REF,f):
    x,y=f.split('/');v=val(x)/val(y)
   else:raise AssertionError('Unsupported formula: use numeric results or simple SUM / cell division')
   active.remove(a)
  cache[a]=v;return v
 def merged(r,c):
  for rg in s.merged_cells.ranges:
   if rg.min_row<=r<=rg.max_row and rg.min_col<=c<=rg.max_col:return s.cell(rg.min_row,rg.min_col).value
  return s.cell(r,c).value
 def hasmerge(r1,c1,r2,c2):return any((g.min_row,g.min_col,g.max_row,g.max_col)==(r1,c1,r2,c2) for g in s.merged_cells.ranges)
 headers=C['headers'][:5] if base else C['headers'];rows=C['base_rows'] if base else C['rows'];n=len(headers)
 if base:
  starts=[r for r in range(1,min(s.max_row,20)+1) if [s.cell(r,c).value for c in range(1,n+1)]==headers];assert len(starts)==1,'Base headers missing';start=starts[0]+1
 else:
  starts=[r for r in range(1,min(s.max_row,20)+1) if [merged(r,c) for c in range(1,n+1)]==C['header_paths']];assert len(starts)==1,'Parent headers incorrect';h=starts[0];start=h+2
  assert [merged(h+1,c) for c in range(1,n+1)]==headers,'Child headers incorrect'
  for c1,c2 in [(3,5),(6,7)]:assert hasmerge(h,c1,h,c2),'Required parent header merge missing'
  for c in [1,2]:assert hasmerge(h,c,h+1,c),'Required dimension header merge missing'
  for i in range(7):assert hasmerge(start+9*i,1,start+9*i+8,1),'Incorrect administration merge'
 for i,row in enumerate(rows,start):
  for c,e in enumerate(row,1):
   v=merged(i,c) if c==1 else val(s.cell(i,c).coordinate)
   if type(e) in (int,float):assert type(v) in (int,float) and math.isfinite(v) and math.isclose(v,e,rel_tol=1e-10,abs_tol=1e-8),f'{s.cell(i,c).coordinate}: {v!r} != {e!r}'
   else:assert v==e,f'{s.cell(i,c).coordinate}: {v!r} != {e!r}'
   if not base and c in (6,7) and e is not None:assert re.search(r'\.00(?![0#])',s.cell(i,c).number_format.split(';')[0]),'Average must display two decimals'
 for row in s.iter_rows(min_row=start,max_row=max(s.max_row,start+len(rows)-1),min_col=1,max_col=max(s.max_column,n)):
  for cell in row:
   if cell.row>=start+len(rows) or cell.column>n:assert cell.value is None,'Unexpected data outside report'
 return {'hard_task_success':1,'rows':len(rows),'mode':'reshape' if base else 'main'}
def evaluate(candidate):
    try:
        return {**check(candidate), 'errors': []}
    except Exception as error:
        return {'hard_task_success': 0, 'errors': [str(error) or type(error).__name__]}


if __name__=='__main__':
 p=argparse.ArgumentParser();p.add_argument('submission',nargs='?',default='submission.xlsx');p.add_argument('--base',action='store_true');a=p.parse_args()
 try:print(json.dumps(check(a.submission,a.base)))
 except Exception as e:print(json.dumps({'hard_task_success':0,'error':str(e)}));sys.exit(1)
