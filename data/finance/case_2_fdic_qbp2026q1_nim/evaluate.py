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
                x1,y1,x2,y2=range_boundaries(m[2]+':'+m[3]);
                if (x2-x1+1)*(y2-y1+1)>1000:raise ValueError('range too large')
                return m[1]+'('+ ','.join(f'{get_column_letter(x)}{y}' for y in range(y1,y2+1) for x in range(x1,x2+1))+')'
            f=re.sub(r'(SUM|AVERAGE)\(([A-Z]{1,3}\d+):([A-Z]{1,3}\d+)\)',expand,f)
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
                    if n.func.id=='AVERAGE' and a:return sum(a,Decimal(0))/len(a)
                    if n.func.id=='ROUND' and len(a)==2 and a[1]==int(a[1]) and abs(a[1])<=12:return a[0].quantize(Decimal(10)**-int(a[1]),rounding=ROUND_HALF_UP)
                raise ValueError('unsupported formula; provide numeric result or supported arithmetic')
            result=ev(ast.parse(f,mode='eval').body);self.memo[coord]=result;return result
        finally:self.active.remove(coord)

def same(v,e):
    if type(e) in (int,float):return type(v) in (int,float,Decimal) and math.isfinite(float(v)) and math.isclose(float(v),e,rel_tol=1e-12,abs_tol=1e-9)
    return v==e

def check(path,mode='main'):
    try:
        spec=json.loads((HERE/'gold_canonical.json').read_text());w=load_workbook(path,data_only=False,keep_links=False)
        name='Annual NIM' if mode=='main' else 'Base Panel'
        if w.sheetnames!=[name]:raise ValueError('expected a single '+name+' worksheet')
        s=w[name];hdr=2 if mode=='main' else 1;headers=spec['headers' if mode=='main' else 'base_headers'];rows=spec['rows' if mode=='main' else 'base_rows'];n=len(headers)
        if s.max_row>1000 or s.max_column>50:raise ValueError('unexpected dimensions')
        if [s.cell(hdr,c).value for c in range(1,n+1)]!=headers:raise ValueError('leaf header mismatch')
        if mode=='main':
            if [s.cell(1,c).value for c in (1,3,7,11)]!=spec['groups']:raise ValueError('parent headers mismatch')
            if any(s.cell(1,c).value is not None for c in (2,4,5,6,8,9,10)):raise ValueError('extra parent header content')
            wanted={'A1:B1','C1:F1','G1:J1'}|{f'A{3+i*21}:A{23+i*21}' for i in range(6)}
            if {str(m) for m in s.merged_cells.ranges}!=wanted:raise ValueError('incorrect semantic merges')
        elif s.merged_cells.ranges:raise ValueError('base panel must have explicit labels')
        reader=Reader(s)
        for r,row in enumerate(rows,hdr+1):
            for c,e in enumerate(row,1):
                if mode=='main' and c==1 and (r-3)%21!=0:e=None
                a=s.cell(r,c).coordinate;v=reader.val(a)
                if not same(v,e):raise ValueError(f'{a} {headers[c-1]}: got {v!r}, expected {e!r}')
                if e is not None and (3<=c<=6 or (mode=='main' and c==11)):
                    fmt=s[a].number_format.split(';')[0]
                    if not re.fullmatch(r'(?:#,##)?0\.00(?:"%"|\\%)',fmt):raise ValueError(f'{a}: percent-point values need literal percent display, two decimals')
        if any(s.cell(r,c).value is not None for r in range(1,s.max_row+1) for c in range(1,s.max_column+1) if r>hdr+len(rows) or c>n):raise ValueError('extra records or fields')
        return True,f'PASS ({len(rows)} records)'
    except Exception as e:return False,str(e)
def evaluate(candidate):
    try:
        passed, message = check(candidate)
    except Exception as error:
        passed, message = False, str(error) or type(error).__name__
    return {'hard_task_success': int(passed), 'errors': [] if passed else [message]}


if __name__=='__main__':
    ok,msg=check(Path(sys.argv[1]) if len(sys.argv)>1 else HERE/'gold_output.xlsx',sys.argv[2] if len(sys.argv)>2 else 'main');print(('PASS' if ok else 'FAIL')+': '+msg);sys.exit(0 if ok else 1)
