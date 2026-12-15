"""Grade the semantic table relative to its header, independently of title placement and colours."""
import math, ast, re, operator, sys, json
from pathlib import Path
from functools import lru_cache
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
ROOT=Path(__file__).resolve().parent
def evaluate(path):
    errors=[]
    try:
        g=json.loads((ROOT/'gold_canonical.json').read_text())
        w=load_workbook(path)
        if w.sheetnames!=[g['sheet']]: raise ValueError('Expected a single sheet named '+g['sheet'])
        s=w.active
        if s.sheet_state!='visible' or s.max_row*s.max_column>1000000:raise ValueError('Hidden or oversized sheet')
        cells=[c for row in s for c in row if c.value is not None]
        a,=[c for c in cells if str(c.value).strip()=='Age Group']
        r,c=a.row,a.column
        h,b=len(g['table']),len(g['table'][0])
        actual={(m.min_row-r,m.min_col-c,m.max_row-r,m.max_col-c) for m in s.merged_cells.ranges if m.max_row>=r}
        if actual!=set(map(tuple,g['merges'])):errors.append('Incorrect header or age group merges')
        if any(x.row>=r and (x.row>=r+h or not c<=x.column<c+b) for x in cells):errors.append('Unexpected records or fields')
        ops={ast.Add:operator.add,ast.Sub:operator.sub,ast.Mult:operator.mul,ast.Div:operator.truediv,ast.UAdd:operator.pos,ast.USub:operator.neg}
        @lru_cache(None)
        def calc(addr):
            v=s[addr].value
            if type(v) in (int,float):return float(v)
            if not isinstance(v,str) or not v.startswith('='):raise ValueError('Expected numeric value at '+addr)
            expr=v[1:].upper().replace('$','').strip()
            def expand(match):
                x,y,u,z=range_boundaries(match[0])
                if not (c<=x<=u<c+b and r<=y<=z<r+h):raise ValueError('Invalid range')
                return ','.join(t.coordinate for row in s[match[0]] for t in row)
            expr=re.sub(r'[A-Z]{1,3}\d+:[A-Z]{1,3}\d+',expand,expr)
            def read(t):
                if isinstance(t,ast.Constant) and type(t.value) in (int,float):return float(t.value)
                if isinstance(t,ast.Name) and re.fullmatch('[A-Z]{1,3}[1-9][0-9]*',t.id):return calc(t.id)
                if isinstance(t,ast.BinOp):return ops[type(t.op)](read(t.left),read(t.right))
                if isinstance(t,ast.UnaryOp):return ops[type(t.op)](read(t.operand))
                if isinstance(t,ast.Call) and isinstance(t.func,ast.Name) and t.func.id=='SUM' and not t.keywords:return sum(map(read,t.args))
                raise ValueError('Unsupported formula at '+addr)
            return read(ast.parse(expr,mode='eval').body)
        for i,row in enumerate(g['table']):
            for j,expected in enumerate(row):
                t=s.cell(r+i,c+j)
                if type(expected) in (int,float):
                    if not math.isclose(calc(t.coordinate),expected,abs_tol=1e-9,rel_tol=1e-12):errors.append(t.coordinate+' incorrect value')
                    fmt=re.sub(r'"[^"]*"|\\.', '', t.number_format.split(';')[0])
                    if j in g['percent']:
                        if not re.search(r'0\.0\s*%',fmt):errors.append(t.coordinate+' expected 0.0%')
                    elif '%' in fmt or (j==g['gap'] and not re.search(r'0\.0(?![0#])',fmt)):errors.append(t.coordinate+' incorrect unit or precision')
                elif (t.value.strip() if isinstance(t.value,str) else t.value)!=expected:errors.append(t.coordinate+' incorrect header or key')
    except Exception as e:errors.append(str(e) or type(e).__name__)
    return dict(hard_task_success=int(not errors),errors=errors)
if __name__=='__main__':
    result=evaluate(sys.argv[1] if len(sys.argv)>1 else ROOT/'gold_output.xlsx')
    print(json.dumps(result));sys.exit(1-result['hard_task_success'])
