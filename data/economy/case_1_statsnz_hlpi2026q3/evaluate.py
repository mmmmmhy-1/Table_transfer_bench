"""Independent contract checker. Usage: python evaluate.py submission.xlsx [--input input.xlsx].
Accepts numeric results and supported simple subtraction / ROUND formulas; never runs submitted code.
"""
import argparse,math,re,json
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.worksheet.cell_range import CellRange
ROOT=Path(__file__).resolve().parent
GAPS=['Income Gap','Expenditure Gap','Superannuitant Gap','Beneficiary Gap']
PARENTS=[('Household groups','B1:E1'),('Income quintiles','F1:J1'),('Expenditure quintiles','K1:O1'),('Derived cost gaps (pp)','P1:S1')]
def norm(v):return ' '.join(str(v or '').split())
def eq(x,y):return type(x) in (int,float) and math.isfinite(x) and math.isclose(x,y,rel_tol=1e-12,abs_tol=1e-9)
def read_source(path):
    w=load_workbook(path,data_only=True)['Sheet1']; out={}; headers=[]
    for r in range(8,22):headers.append((w.cell(r,1).value,w.cell(r,2).value))
    for c in range(3,28,2):
        v=w.cell(7,c).value; q=f'{2000+v.day} Q{v.month//3}'; assert q not in out
        row=[w.cell(r,c).value for r in range(8,22)]
        d={code:value for (_,code),value in zip(headers,row)}
        # Use semantic series IDs rather than the builder's output column indices.
        out[q]=row+[d['SIQ1A']-d['SIQ5A'],d['SEQ1A']-d['SEQ5A'],d['SSUPA']-d['SALLA'],d['SBENA']-d['SALLA']]
    return headers,out

def value(w,cached,cell):
    v=cell.value
    if cell.data_type!='f':return v
    # Whitelist an arithmetic subset with cell references only (no external links, macros or arbitrary execution).
    f=v.upper().replace('$','').replace(' ','')
    m=re.fullmatch(r'=(?:ROUND\()?([A-Z]{1,3}[0-9]+)-([A-Z]{1,3}[0-9]+)(?:,([0-9]+)\))?',f)
    if not m:return None
    a,b=(w[m[i]].value for i in (1,2))
    if type(a) not in (int,float) or type(b) not in (int,float):return None
    result=a-b
    if m[3] is not None:result=round(result,int(m[3]))
    cv=cached[cell.coordinate].value
    if cv is not None and not eq(cv,result):return None
    return result

def literal_percent(fmt):
    # Require literal percent, no unescaped/unquoted active percent scaling; one visible decimal.
    if '%' not in fmt or '0.0' not in fmt:return False
    active=re.sub(r'"[^"]*"|\\.', '',fmt)
    return '%' not in active

def check(path,source=ROOT/'input.xlsx'):
    errors=[]; headers,expected=read_source(source); wb=load_workbook(path); cb=load_workbook(path,data_only=True)
    if len(wb.worksheets)!=1:return ['Expected exactly one worksheet']
    w=wb.active; cached=cb.active
    filled=[cell for cell in w._cells.values() if cell.value is not None]
    anchors=[cell for cell in filled if norm(cell.value)=='Quarter']
    if len(anchors)!=1:return ['Expected exactly one Quarter header']
    start_row,start_col=anchors[0].row,anchors[0].column
    def at(row,col):
        return w.cell(start_row+row-1,start_col+col-1)
    def shifted(address):
        area=CellRange(address)
        area.shift(row_shift=start_row-1,col_shift=start_col-1)
        return str(area)
    merges={str(x) for x in w.merged_cells.ranges if x.min_row!=x.max_row or x.min_col!=x.max_col}
    req={shifted(address) for address in ['A1:A2',*(ref for _,ref in PARENTS)]}
    if merges!=req:errors.append('Incorrect header merge structure')
    for name,rg in PARENTS:
        if norm(w[shifted(rg).split(':')[0]].value)!=name:errors.append('Incorrect parent '+name)
    for i,(label,code) in enumerate(headers,2):
        if norm(at(2,i).value)!=norm(f'{label} HPIQ.{code}'):errors.append(f'Incorrect series header {i}')
    for i,name in enumerate(GAPS,16):
        if norm(at(2,i).value)!=name:errors.append('Incorrect gap header '+name)
    allowed={(at(1,1).row,at(1,1).column)}
    allowed.update((w[shifted(ref).split(':')[0]].row,w[shifted(ref).split(':')[0]].column) for _,ref in PARENTS)
    allowed.update((at(2,col).row,at(2,col).column) for col in range(2,20))
    for r,(quarter,values) in enumerate(expected.items(),3):
        if at(r,1).value!=quarter:errors.append(f'Incorrect quarter at row {r}')
        for c,v in enumerate(values,2):
            cell=at(r,c); actual=value(w,cached,cell)
            if not eq(actual,v):errors.append(f'Incorrect numeric value {cell.coordinate}: {actual!r} expected {v!r}')
            if c<=15 and not literal_percent(cell.number_format):errors.append(f'Incorrect percentage display {cell.coordinate}')
            if c>=16 and ('0.0' not in cell.number_format or '%' in cell.number_format):errors.append(f'Incorrect gap display {cell.coordinate}')
    for c in filled:
        in_records=(start_row+2<=c.row<=start_row+len(expected)+1 and start_col<=c.column<start_col+19)
        if (c.row,c.column) not in allowed and not in_records:errors.append('Unexpected extra content '+c.coordinate)
    return errors


def evaluate(path):
    try:
        errors=check(path)
    except Exception as error:
        errors=[str(error) or type(error).__name__]
    return {'hard_task_success':int(not errors),'errors':errors[:30]}
if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('submission',nargs='?',default='submission.xlsx');p.add_argument('--input',default=str(ROOT/'input.xlsx'));a=p.parse_args()
    try: e=check(a.submission,a.input)
    except Exception as exc:e=[str(exc)]
    print(json.dumps({'hard_task_success':int(not e),'errors':e},ensure_ascii=False,indent=2));raise SystemExit(bool(e))
