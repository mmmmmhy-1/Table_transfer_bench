"""Independent canonical checker. No execution of submitted code or Excel macros.
Supports literals and a small, safe arithmetic formula subset (cell refs, SUM, ROUND).
"""
from pathlib import Path
import json, re, ast, sys, math, operator
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries, get_column_letter
HERE=Path(__file__).parent

class Reader:
    def __init__(self,s):self.s=s;self.active=set();self.memo={}
    def val(self,coord):
        coord=coord.replace('$','').upper()
        if coord in self.memo:return self.memo[coord]
        if coord in self.active or len(self.active)>50:raise ValueError('circular/deep formula')
        c=self.s[coord];v=c.value
        if c.data_type!='f':return v
        self.active.add(coord)
        try:
            f=v[1:].replace('$','').upper()
            if len(f)>2000:raise ValueError('formula too long')
            def expand(m):
                x1,y1,x2,y2=range_boundaries(m[1]+':'+m[2]);
                if (x2-x1+1)*(y2-y1+1)>1000:raise ValueError('range too large')
                return 'SUM('+','.join(f'{get_column_letter(x)}{y}' for y in range(y1,y2+1) for x in range(x1,x2+1))+')'
            f=re.sub(r'SUM\(([A-Z]{1,3}\d+):([A-Z]{1,3}\d+)\)',expand,f)
            def ev(n):
                if isinstance(n,ast.Constant) and type(n.value) in (int,float):return Decimal(str(n.value))
                if isinstance(n,ast.Name) and re.fullmatch(r'[A-Z]{1,3}[1-9]\d*',n.id):
                    v=self.val(n.id)
                    if type(v) not in (int,float,Decimal):raise ValueError('non numeric reference')
                    return Decimal(str(v))
                if isinstance(n,ast.UnaryOp) and type(n.op) in (ast.UAdd,ast.USub):return ev(n.operand)*(1 if isinstance(n.op,ast.UAdd) else -1)
                if isinstance(n,ast.BinOp) and type(n.op) in (ast.Add,ast.Sub,ast.Mult,ast.Div):return {ast.Add:operator.add,ast.Sub:operator.sub,ast.Mult:operator.mul,ast.Div:operator.truediv}[type(n.op)](ev(n.left),ev(n.right))
                if isinstance(n,ast.Call) and isinstance(n.func,ast.Name) and not n.keywords:
                    a=[ev(x) for x in n.args]
                    if n.func.id=='SUM':return sum(a,Decimal(0))
                    if n.func.id=='ROUND' and len(a)==2 and a[1]==int(a[1]) and abs(a[1])<=12:return a[0].quantize(Decimal(10)**-int(a[1]),rounding=ROUND_HALF_UP)
                raise ValueError('unsupported formula; provide numeric result or supported arithmetic')
            result=ev(ast.parse(f,mode='eval').body);self.memo[coord]=result;return result
        finally:self.active.remove(coord)

def same(v,e):
    if isinstance(e,(int,float)) and not isinstance(e,bool):return type(v) in (int,float,Decimal) and math.isfinite(float(v)) and abs(float(v)-e)<=1e-9
    return v==e

def check(path,mode='main'):
    w=load_workbook(path,data_only=False,keep_links=False)
    if len(w.sheetnames)!=1:return False,'expected one output sheet'
    s=w.active;rd=Reader(s)
    if s.max_row>100 or s.max_column>30:return False,'unexpected extra rows/columns'
    if mode!='main':
        spec=json.loads((HERE/'diagnostics/intermediate_contracts.json').read_text())[mode]
        if [c.value for c in s[1]][:len(spec['header'])]!=spec['header']:return False,'diagnostic schema'
        actual=[]
        for row in s.iter_rows(min_row=2):
            if any(c.value is not None for c in row):
                if any(c.value is not None for c in row[len(spec['header']):]):return False,'extra diagnostic field'
                actual.append([rd.val(c.coordinate) for c in row[:len(spec['header'])]])
        expected=spec['rows'];actual.sort(key=lambda r:(str(r[0]),r[1]));expected.sort(key=lambda r:(r[0],r[1]))
        return (len(actual)==len(expected) and all(all(same(v,e) for v,e in zip(a,b)) for a,b in zip(actual,expected)),'diagnostic record multiset')
    spec=json.loads((HERE/'gold_canonical.json').read_text());roots=[r for r in range(1,min(s.max_row,20)+1) if s.cell(r,1).value=='Sector' and s.cell(r,2).value==spec['header_root']]
    if len(roots)!=1:return False,'header root missing/ambiguous'
    h=roots[0]; merges={str(m) for m in s.merged_cells.ranges}; required={f'A{h}:A{h+2}',f'B{h}:J{h}',f'B{h+1}:D{h+1}',f'E{h+1}:G{h+1}',f'H{h+1}:J{h+1}'}
    if not required<=merges:return False,'semantic header merge mismatch'
    for i,c in enumerate([2,5,8]):
        if s.cell(h+1,c).value!=spec['metric_groups'][i]:return False,'metric parent mismatch'
        for j,child in enumerate(spec['children']):
            if s.cell(h+2,c+j).value!=child:return False,'metric child mismatch'
    for i,row in enumerate(spec['rows'],h+3):
        for j,e in enumerate(row,1):
            c=s.cell(i,j);v=rd.val(c.coordinate)
            if not same(v,e):return False,f'{c.coordinate}: expected {e}, got {v}'
            if j in (4,7,10) and not re.fullmatch(r'[#0,]+\.0%',c.number_format):return False,f'{c.coordinate}: percentage format must be 0.0%'
            if j in (8,9) and not re.fullmatch(r'[#0,]+\.00',c.number_format):return False,f'{c.coordinate}: price format must be 0.00'
    end=h+2+len(spec['rows'])
    for row in s.iter_rows():
        for c in row:
            if c.value is None:continue
            if c.row<h:
                if c.column!=1 or c.data_type=='f' or not isinstance(c.value,str):return False,'unexpected content before header'
            elif c.row>end or c.column>10:return False,'unexpected data outside report'
    return True,'all source, derived, aggregate and semantic header checks passed'
def evaluate(candidate):
    try:
        passed, message = check(candidate)
    except Exception as error:
        passed, message = False, str(error) or type(error).__name__
    return {'hard_task_success': int(passed), 'errors': [] if passed else [message]}


if __name__=='__main__':
    try:ok,reason=check(sys.argv[1],sys.argv[2] if len(sys.argv)>2 else 'main')
    except Exception as e:ok,reason=False,str(e)
    print(json.dumps({'hard_task_success':int(ok),'reason':reason},ensure_ascii=False));sys.exit(0 if ok else 1)
