import argparse, ast, json, math, re, sys
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
HERE=Path(__file__).resolve().parent
C=json.loads((HERE/'gold_canonical.json').read_text(encoding='utf-8'))

def value(ws,r,c,active=None):
    cell=ws.cell(r,c); v=cell.value
    if cell.data_type!='f': return v
    active=set() if active is None else active
    if cell.coordinate in active or len(active)>40: raise ValueError('Circular/deep formula')
    if len(v)>500: raise ValueError('Formula too long')
    expr=v[1:].replace('$','').upper(); active.add(cell.coordinate)
    tree=ast.parse(expr,mode='eval')
    def calc(n):
        if isinstance(n,ast.Expression): return calc(n.body)
        if isinstance(n,ast.Constant) and type(n.value) in (int,float): return n.value
        if isinstance(n,ast.Name) and re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]{0,5}',n.id):
            p=ws[n.id]
            if p.row>10000 or p.column>1000: raise ValueError('Out-of-scope formula reference')
            a=value(ws,p.row,p.column,active)
            if type(a) not in (int,float): raise ValueError('Non-numeric formula operand')
            return a
        if isinstance(n,ast.UnaryOp) and isinstance(n.op,(ast.UAdd,ast.USub)): return calc(n.operand)*(1 if isinstance(n.op,ast.UAdd) else -1)
        if isinstance(n,ast.BinOp):
            a,b=calc(n.left),calc(n.right)
            if isinstance(n.op,ast.Add):return a+b
            if isinstance(n.op,ast.Sub):return a-b
            if isinstance(n.op,ast.Mult):return a*b
            if isinstance(n.op,ast.Div):return a/b
        raise ValueError('Unsupported formula: '+expr)
    try:return calc(tree)
    finally:active.remove(cell.coordinate)

def equal(a,b):
    if b is None:return a in (None,'')
    if type(b) in (int,float):return type(a) in (int,float) and math.isfinite(a) and math.isclose(a,b,rel_tol=1e-10,abs_tol=1e-9)
    return a==b

def check(path,mode='full'):
    try:
        w=openpyxl.load_workbook(path,data_only=False,keep_links=False)
        if len(w.worksheets)!=1:return ['Exactly one worksheet required']
        s=w.active; errors=[]
        rows=C['rows']
        start_row=start_col=1
        filled=[cell for cell in s._cells.values() if cell.value is not None]
        if mode=='full':
            if s.title!=C['sheet']:errors.append('Wrong worksheet name')
            anchors=[c for c in filled if c.value=='Category hierarchy']
            if len(anchors)!=1:return ['Expected exactly one Category hierarchy header']
            start_row,start_col=anchors[0].row,anchors[0].column
            def at(row,col):
                return s.cell(start_row+row-1,start_col+col-1)
            def shifted(ref):
                area=CellRange(ref)
                area.shift(row_shift=start_row-1,col_shift=start_col-1)
                return str(area)
            merges={str(x) for x in s.merged_cells.ranges if x.min_row!=x.max_row or x.min_col!=x.max_col}
            expected={shifted(ref) for ref in C['header_merges']+C['group_merges']}
            if merges!=expected:errors.append('Semantic merge mismatch')
            for col,h in enumerate(C['headers'],1):
                if at(2,col).value!=h:errors.append(f'Child header {col}')
            for ref in C['header_merges']:
                cell=s[shifted(ref).split(':')[0]]
                if str(cell.value)!=C['parents'][cell.column-start_col]:errors.append('Parent header '+ref)
            parent_anchors={s[shifted(ref).split(':')[0]].coordinate for ref in C['header_merges']}
            if any(c.row==start_row and c.coordinate not in parent_anchors for c in filled):
                errors.append('Unexpected data in parent header')
            group_anchors={r:val['group'] for r,val in enumerate(rows,3) if r==3 or val['group']!=rows[r-4]['group']}
            for r,o in enumerate(rows,3):
                exp=[group_anchors.get(r),o['item'],o['level'],o['id'],o['parent']]+o['indexes']+[o['qoq'],o['yoy'],o['gap']]
                for c,b in enumerate(exp,1):
                    cell=at(r,c)
                    a=value(s,cell.row,cell.column)
                    if not equal(a,b):errors.append(f'{get_column_letter(c)}{r}: {a!r} != {b!r}')
                for c in (19,20):
                    if at(r,c).number_format not in ('0.00%','0.00%;-0.00%'):errors.append(f'Percentage format {r},{c}')
                if o['gap'] is not None and at(r,21).number_format not in ('0.00','0.00" pp"'):errors.append(f'Gap format {r}')
            maxrow,maxcol=len(rows)+2,21
        else:
            if mode=='hierarchy':headers=['Group','Item','Level','Series ID','Parent Series ID']; exp=[[o['group'],o['item'],o['level'],o['id'],o['parent']] for o in rows]
            elif mode=='growth':headers=['Series ID','QoQ (%)','YoY (%)'];exp=[[o['id'],o['qoq'],o['yoy']] for o in rows]
            elif mode=='oracle_gap':headers=['Series ID','Parent YoY Gap (pp)'];exp=[[o['id'],o['gap']] for o in rows]
            else:raise ValueError('Unknown mode')
            if s.merged_cells.ranges:errors.append('Diagnostic requires flat table')
            for c,h in enumerate(headers,1):
                if s.cell(1,c).value!=h:errors.append(f'Header {c}')
            for r,line in enumerate(exp,2):
                for c,b in enumerate(line,1):
                    a=value(s,r,c)
                    if not equal(a,b):errors.append(f'{r},{c}: {a!r} != {b!r}')
            maxrow,maxcol=len(exp)+1,len(headers)
        for cell in filled:
            if not (start_row<=cell.row<start_row+maxrow and start_col<=cell.column<start_col+maxcol):
                errors.append(f'Unexpected data at {cell.coordinate}')
        return errors
    except Exception as exc:return [f'{type(exc).__name__}: {exc}']

def evaluate(path):
    errors=check(path)
    return {'hard_task_success':int(not errors),'errors':errors[:30]}


if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('submission',nargs='?',default=str(HERE/'submission.xlsx'));p.add_argument('--mode',choices=['full','hierarchy','growth','oracle_gap'],default='full');args=p.parse_args()
    errors=check(args.submission,args.mode);print(json.dumps({'hard_task_success':int(not errors),'errors':errors[:30]},ensure_ascii=False));sys.exit(bool(errors))
