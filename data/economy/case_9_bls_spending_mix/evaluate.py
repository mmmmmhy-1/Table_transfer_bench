"""Relative table grading. Only a small, explicit subset of Excel formulas is evaluated."""
import ast, json, math, operator, re, sys
from functools import lru_cache
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
ROOT=Path(__file__).resolve().parent
def marked(t):
    parts=t.number_format.split(';')
    n=1 if isinstance(t.value,(float,int)) and t.value<0 and len(parts)>1 else 0
    return 'b/' in parts[n].replace(chr(92),'').replace('"','')
def evaluate(path):
    errors=[]
    try:
        ref=json.loads((ROOT/'gold_canonical.json').read_text())
        w=load_workbook(path)
        if w.sheetnames!=[ref['sheet']]: raise ValueError('Expected one sheet named '+ref['sheet'])
        s=w.active
        if s.sheet_state!='visible' or s.max_row*s.max_column>500000:raise ValueError('Hidden or oversized sheet')
        cells=[t for row in s for t in row if t.value is not None]
        def anchor(name):
            hits=[t for t in cells if t.value==name]
            if len(hits)!=1: raise ValueError('Expected a unique '+name+' heading')
            return hits[0].row,hits[0].column
        first,col=anchor(ref['main']['data'][0][0])
        blocks=[(first,col,ref['main'])]
        if 'summary' in ref:
            r,k=anchor('Expenditure Composition Comparison')
            if r<first+len(ref['main']['data']):raise ValueError('Summary must follow the main table')
            blocks.append((r,k,ref['summary']))
        def inside(y,x):return any(r<=y<r+len(b['data']) and k<=x<k+len(b['data'][0]) for r,k,b in blocks)
        if any(not inside(t.row,t.column) and (t.row>=first or t.data_type in ('n','f')) for t in cells):errors.append('Unexpected records or fields')
        merges={(m.min_row,m.min_col,m.max_row,m.max_col) for m in s.merged_cells.ranges if m.max_row>=first}
        required={(r+a,k+b,r+c,k+d) for r,k,block in blocks for a,b,c,d in block['merges']}
        if merges!=required:errors.append('Incorrect merged headings or hierarchy spans')
        ops={ast.Add:operator.add,ast.Sub:operator.sub,ast.Mult:operator.mul,ast.Div:operator.truediv,ast.USub:operator.neg,ast.UAdd:operator.pos,ast.GtE:operator.ge,ast.Eq:operator.eq}
        @lru_cache(None)
        def calc(addr):
            cell=s[addr];v=cell.value
            if cell.data_type!='f':return v
            def expand(m):
                x,y,u,z=range_boundaries(m[0])
                if not inside(y,x) or not inside(z,u) or (z-y+1)*(u-x+1)>5000:raise ValueError('Invalid range')
                return '['+','.join(t.coordinate for row in s[m[0]] for t in row)+']'
            expr=re.sub(r'[A-Za-z]{1,3}\d+:[A-Za-z]{1,3}\d+',expand,v[1:].replace('$','').strip())
            expr=re.sub(r'(?<![<>=])=(?!=)','==',expr)
            def read(t):
                if isinstance(t,ast.Constant) and type(t.value) in (int,float,str):return t.value if isinstance(t.value,str) else float(t.value)
                if isinstance(t,ast.Name) and re.fullmatch('[A-Za-z]{1,3}[1-9][0-9]*',t.id):return calc(t.id.upper())
                if isinstance(t,ast.BinOp):return ops[type(t.op)](float(read(t.left)),float(read(t.right)))
                if isinstance(t,ast.UnaryOp):return ops[type(t.op)](float(read(t.operand)))
                if isinstance(t,ast.Compare) and len(t.ops)==1:return ops[type(t.ops[0])](read(t.left),read(t.comparators[0]))
                if isinstance(t,ast.List):return list(map(read,t.elts))
                if isinstance(t,ast.Call) and isinstance(t.func,ast.Name) and not t.keywords:
                    fn=t.func.id.upper();a=t.args
                    if fn=='IF' and len(a)==3:return read(a[1] if read(a[0]) else a[2])
                    if fn=='COUNTIF' and len(a)==2:return read(a[0]).count(read(a[1]))
                    if fn=='SUM':return sum(sum(x) if isinstance(x,list) else x for x in map(read,a))
                raise ValueError('Unsupported formula at '+addr)
            return read(ast.parse(expr,mode='eval').body)
        for r,k,b in blocks:
            flags=set(b['flags'])
            for i,row in enumerate(b['data']):
                for j,expected in enumerate(row):
                    t=s.cell(r+i,k+j);x=calc(t.coordinate)
                    if (str(i)+','+str(j) in flags)!=marked(t):errors.append(t.coordinate+' b/ warning mismatch')
                    if type(expected) in (float,int):
                        if type(x) not in (float,int) or not math.isclose(x,expected,abs_tol=1e-9,rel_tol=1e-12):errors.append(t.coordinate+' incorrect number')
                        fmt=re.sub(r'"[^"]*"|\\.', '', t.number_format.split(';')[0])
                        digits=b['percent'].get(str(j))
                        if digits and not re.search(r'0\.'+'0'*digits+r'\s*%',fmt):errors.append(t.coordinate+' incorrect percentage format')
                        if not digits and '%' in fmt:errors.append(t.coordinate+' incorrect scale')
                        if (('summary' in ref and b is ref['summary'] and j==3) or (ref['sheet']=='Income and Spending' and j in (9,10))) and not re.search(r'0[.]00(?![0#])',fmt):errors.append(t.coordinate+' expected two decimal places')
                    elif (x.strip() if isinstance(x,str) else x)!=expected:errors.append(t.coordinate+' incorrect label, code or status')
    except Exception as e:errors.append(str(e) or type(e).__name__)
    return dict(hard_task_success=int(not errors),errors=errors[:40])
if __name__=='__main__':
    result=evaluate(sys.argv[1] if len(sys.argv)>1 else ROOT/'gold_output.xlsx')
    print(json.dumps(result));sys.exit(1-result['hard_task_success'])
