import json, math, re, ast, operator, sys
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
ROOT=Path(__file__).resolve().parent
TYPES=['Individuals','Corporations','Partnerships']
def evaluate(path):
    errors=[]
    try:
        w=load_workbook(path,data_only=False)
        if w.sheetnames!=['Annual Comparison']: return {'hard_task_success':0,'errors':['Expected exactly one Annual Comparison worksheet']}
        s=w.active
        anchors=[c for row in s for c in row if c.value=='Item']
        if len(anchors)!=1: raise ValueError('Expected one Item header')
        h,c=anchors[0].row-3,anchors[0].column
        if h<2 or h+3>s.max_row: raise ValueError('Missing header levels')
        if not any(x.value=='All monetary amounts in thousands of US dollars' for row in s.iter_rows(max_row=h-1) for x in row): errors.append('Missing unit note')
        def check(r,k,v):
            if s.cell(r,k).value!=v: errors.append(f'{s.cell(r,k).coordinate}: expected header {v!r}')
        merges={str(m) for m in s.merged_cells.ranges}
        def merge(r,k,n,m):
            from openpyxl.utils import get_column_letter as L
            a=f'{L(k)}{r}:{L(k+m-1)}{r+n-1}'
            if a not in merges: errors.append('Missing semantic merge '+a)
        check(h+3,c+1,'Line No.');check(h+2,c,'Forms 8824 filed');merge(h+2,c,1,2)
        for r in (h,h+1):
            for k in (c,c+1): check(r,k,None)
        counts=[]
        pct=set()
        for i,t in enumerate(TYPES):
            k=c+2+8*i;check(h,k,t);merge(h,k,1,8)
            for j,y in enumerate([2011,2012,2013]):
                q=k+(0 if j==0 else 2+3*(j-1))
                if str(s.cell(h+1,q).value)!=str(y): errors.append('Incorrect tax year '+s.cell(h+1,q).coordinate)
                merge(h+1,q,1,2 if j==0 else 3);merge(h+2,q,1,2 if j==0 else 3);counts.append(s.cell(h+2,q));check(h+3,q,'Frequency');check(h+3,q+1,'Amount')
                if j: check(h+3,q+2,'Amount YoY (%)');pct.add(q+2)
        canonical=json.loads((ROOT/'gold_canonical.json').read_text());rows=canonical['rows']
        # Safely resolve arithmetic formulas with local A1 references only, no execution or external access.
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
        for cell,v in zip(counts,canonical['filing_counts']):
            actual=numeric(cell)
            if type(actual) not in (int,float) or actual!=v: errors.append(f'{cell.coordinate}: incorrect filing count')
        start=h+4
        for i,record in enumerate(rows):
            for j,v in enumerate(record):
                cell=s.cell(start+i,c+j)
                try: actual=numeric(cell)
                except Exception as e: errors.append(f'{cell.coordinate}: {e}');continue
                if v is None: ok=actual is None
                elif isinstance(v,(int,float)): ok=type(actual) in (int,float) and math.isfinite(actual) and math.isclose(actual,v,rel_tol=1e-12,abs_tol=1e-10)
                else: ok=actual==v
                if not ok: errors.append(f'{cell.coordinate}: incorrect value')
                if c+j in pct and v is not None and not re.search(r'(?:0|#)\.00%',cell.number_format.split(';')[0]): errors.append(f'{cell.coordinate}: expected two-decimal numeric percentage')
        for row in s:
            for cell in row:
                if cell.value is not None and cell.row>=h and not (h<=cell.row<start+len(rows) and c<=cell.column<c+26):
                    errors.append(f'{cell.coordinate}: unexpected extra report content')
        return {'hard_task_success':int(not errors),'errors':errors}
    except Exception as e: return {'hard_task_success':0,'errors':[str(e)]}
if __name__=='__main__':
    result=evaluate(sys.argv[1]);print(json.dumps(result));sys.exit(0 if result['hard_task_success'] else 1)
