import json, math, re, ast, operator, sys
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as L
ROOT=Path(__file__).resolve().parent
def evaluate(path):
    errors=[]
    try:
        w=load_workbook(path,data_only=False)
        if w.sheetnames!=['Expenditure Analysis']: return {'hard_task_success':0,'errors':['Expected exactly one Expenditure Analysis worksheet']}
        s=w.active
        expected=json.loads((ROOT/'gold_canonical.json').read_text(encoding='utf-8'))
        anchors=[c for row in s for c in row if c.value=='Year']
        if len(anchors)!=1: raise ValueError('Expected one Year header')
        h,c=anchors[0].row,anchors[0].column
        if h<2: raise ValueError('Missing title or unit note')
        above=[x.value for row in s.iter_rows(max_row=h-1) for x in row if x.value is not None]
        if expected['source_title'] not in above: errors.append('Missing original title')
        if not any(isinstance(v,str) and 'millions of nominal U.S. dollars' in v for v in above): errors.append('Missing unit note')
        merges={str(m) for m in s.merged_cells.ranges}
        def check(r,k,v):
            if s.cell(r,k).value!=v: errors.append(f'{s.cell(r,k).coordinate}: expected {v!r}')
        def merge(r,k,n,m):
            a=f'{L(k)}{r}:{L(k+m-1)}{r+n-1}'
            if a not in merges: errors.append('Missing semantic merge '+a)
        merge(h,c,3,1);check(h,c+1,'Food');merge(h,c+1,1,20);check(h,c+21,'Alcohol');merge(h,c+21,1,10)
        k=c+1;pct=set()
        for g in expected['groups']:
            width=len(g['idx'])+2
            check(h+1,k,g['context']);merge(h+1,k,1,width);pct.add(k+width-1);k+=width
        for j,v in enumerate(expected['leaf_headers'],1):check(h+2,c+j,v)
        def numeric(cell,seen=frozenset()):
            v=cell.value
            if not isinstance(v,str) or not v.startswith('='): return v
            if cell.coordinate in seen: raise ValueError('Circular formula')
            expr=v[1:].replace('$','').strip()
            if expr.upper().startswith('IFERROR(') and expr.endswith(',"")'):
                expr=expr[8:-4]
            def sub(m):
                x=numeric(s[m.group(0)],seen|{cell.coordinate})
                if isinstance(x,bool) or not isinstance(x,(int,float)): raise ValueError('Non-numeric formula reference')
                return repr(x)
            expr=re.sub(r'\b[A-Za-z]{1,3}[1-9][0-9]*\b',sub,expr)
            ops={ast.Add:operator.add,ast.Sub:operator.sub,ast.Mult:operator.mul,ast.Div:operator.truediv,ast.UAdd:operator.pos,ast.USub:operator.neg}
            def ev(n):
                if isinstance(n,ast.Constant) and type(n.value) in (int,float): return n.value
                if isinstance(n,ast.BinOp) and type(n.op) in ops: return ops[type(n.op)](ev(n.left),ev(n.right))
                if isinstance(n,ast.UnaryOp) and type(n.op) in ops: return ops[type(n.op)](ev(n.operand))
                raise ValueError('Unsupported formula')
            return ev(ast.parse(expr,mode='eval').body)
        start=h+3
        rows=expected['rows']
        for i,row in enumerate(rows):
            for j,v in enumerate(row):
                cell=s.cell(start+i,c+j)
                try: actual=numeric(cell)
                except Exception as e: errors.append(f'{cell.coordinate}: {e}');continue
                if v is None: ok=actual is None
                else: ok=type(actual) in (int,float) and math.isfinite(actual) and math.isclose(actual,v,rel_tol=1e-12,abs_tol=1e-9)
                if not ok: errors.append(f'{cell.coordinate}: incorrect value')
                if c+j in pct and v is not None and not re.search(r'(?:0|#)\.00%',cell.number_format.split(';')[0]): errors.append(f'{cell.coordinate}: expected numeric percentage with two decimals')
        found=[]
        for row in s:
            for cell in row:
                if cell.value is None: continue
                if cell.row>=start+len(rows):
                    found.append(cell.value)
                elif cell.row>=h and not c<=cell.column<c+31: errors.append(f'{cell.coordinate}: extra report content')
        if found!=expected['source_notes']: errors.append('Expected original revision and source notes below records, no additional records')
        return {'hard_task_success':int(not errors),'errors':errors}
    except Exception as e: return {'hard_task_success':0,'errors':[str(e)]}
if __name__=='__main__':
    result=evaluate(sys.argv[1]);print(json.dumps(result));sys.exit(0 if result['hard_task_success'] else 1)
