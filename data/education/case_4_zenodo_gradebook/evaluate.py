"""Independent semantic checker; never executes Python or arbitrary Excel code from submissions."""
import argparse,json,math,sys
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import range_boundaries, get_column_letter
P=Path(__file__).resolve().parent
sys.path.insert(0, str(P.parents[2]))
from scripts.table_block_eval import blocks_from_snapshot, evaluate_blocks

class Values:
    def __init__(self,ws):self.ws=ws;self.cache={};self.active=set()
    def cell(self,coord):
        coord=coord.replace('$','');c=self.ws[coord]
        if coord in self.cache:return self.cache[coord]
        if coord in self.active:raise ValueError('circular reference '+coord)
        v=c.value
        if c.data_type=='f':
            self.active.add(coord)
            try:v=Parser(v,self).run()
            finally:self.active.remove(coord)
        if c.data_type=='e':raise ValueError('Excel error at '+coord)
        self.cache[coord]=v;return v
    def ref(self,s):
        if '!' in s or '[' in s:raise ValueError('only local cell references supported')
        if ':' not in s:return self.cell(s)
        a,b,c,d=range_boundaries(s.replace('$',''))
        if a is None or b is None or (c-a+1)*(d-b+1)>100000:raise ValueError('invalid range')
        return [self.cell(self.ws.cell(r,k).coordinate) for r in range(b,d+1) for k in range(a,c+1)]

class Parser:
    def __init__(self,formula,values):self.ts=[t for t in Tokenizer(formula).items if t.type!='WHITE-SPACE'];self.i=0;self.val=values
    def pop(self):t=self.ts[self.i];self.i+=1;return t
    def run(self):
        v=self.expr(0)
        if self.i!=len(self.ts):raise ValueError('unsupported formula syntax')
        return v
    def expr(self,minp):
        t=self.pop()
        if t.type=='OPERATOR-PREFIX':v=self.expr(4);v=-v if t.value=='-' else v
        elif t.type=='OPERAND':
            if t.subtype=='NUMBER':v=float(t.value)
            elif t.subtype=='TEXT':v=t.value[1:-1].replace('""','"')
            elif t.subtype=='LOGICAL':v=t.value=='TRUE'
            elif t.subtype=='RANGE':v=self.val.ref(t.value)
            else:raise ValueError('unsupported operand')
        elif t.type=='PAREN' and t.subtype=='OPEN':
            v=self.expr(0);assert self.pop().subtype=='CLOSE'
        elif t.type=='FUNC' and t.subtype=='OPEN':
            args=[]
            if self.ts[self.i].subtype!='CLOSE':
                while True:
                    args.append(self.expr(0))
                    if self.ts[self.i].type!='SEP':break
                    self.pop()
            assert self.pop().subtype=='CLOSE';v=self.func(t.value[:-1].upper(),args)
        else:raise ValueError('unsupported token '+t.value)
        precedence={'=':1,'<>':1,'<':1,'>':1,'<=':1,'>=':1,'+':2,'-':2,'*':3,'/':3,'^':4}
        while self.i<len(self.ts):
            t=self.ts[self.i]
            if t.type=='OPERATOR-POSTFIX' and t.value=='%':self.pop();v/=100;continue
            if t.type!='OPERATOR-INFIX' or precedence.get(t.value,0)<minp or t.value not in precedence:break
            self.pop();op=t.value;w=self.expr(precedence[op]+(0 if op=='^' else 1))
            if op=='+':v=v+w
            elif op=='-':v=v-w
            elif op=='*':v=v*w
            elif op=='/':v=v/w
            elif op=='^':v=v**w
            elif op=='=':v=v==w
            elif op=='<>':v=v!=w
            elif op=='<':v=v<w
            elif op=='>':v=v>w
            elif op=='<=':v=v<=w
            else:v=v>=w
        return v
    def func(self,name,args):
        a=[v for x in args for v in (x if isinstance(x,list) else [x])]; nums=[v for v in a if type(v) in (float,int)]
        if name=='SUM':return sum(nums)
        if name=='COUNT':return len(nums)
        if name=='AVERAGE':return sum(nums)/len(nums)
        if name=='ABS':return abs(args[0])
        if name=='IF':return args[1] if args[0] else args[2]
        if name=='COUNTIF':return sum((str(v).casefold()==str(args[1]).casefold()) for v in args[0])
        if name=='AND':return all(a)
        if name=='OR':return any(a)
        if name=='ROUND':return round(args[0],int(args[1]))
        if name=='MIN':return min(nums)
        if name=='MAX':return max(nums)
        raise ValueError('unsupported Excel function '+name+'; submit recalculated numeric values or supported formulas')

def equal(a,b):
    if type(b) in (float,int):return type(a) in (float,int) and math.isfinite(a) and math.isclose(a,b,rel_tol=1e-10,abs_tol=1e-8)
    return a==b


def main_blocks():
    canonical=json.loads((P/'gold_canonical.json').read_text(encoding='utf-8'))
    metadata=json.loads((P/'metadata.json').read_text(encoding='utf-8'))
    contract=metadata['rules']['output_contract']
    detail, summary=contract['sheets'][0]['blocks']
    cells={}
    merges=[]

    def put(row,col,value):
        if value is not None:
            cells[f'{get_column_letter(col)}{row}']=value

    start=detail['reference_start_row']
    put(start,1,detail['title'])
    for first,last,name in canonical['header_groups']:
        put(start+1,first+1,name)
        if first<last:
            merges.append(f'{get_column_letter(first+1)}{start+1}:{get_column_letter(last+1)}{start+1}')
    for col,name in enumerate(canonical['headers'],1):
        put(start+2,col,name)
    records=canonical['detail_rows']
    group_start=start+3
    group=records[0][0]
    for row,record in enumerate(records,start+3):
        if record[0]!=group:
            if row-1>group_start:
                merges.append(f'A{group_start}:A{row-1}')
            group_start=row
            group=record[0]
        if row==group_start:
            put(row,1,group)
        for col,value in enumerate(record[1:],2):
            put(row,col,value)
    if row>group_start:
        merges.append(f'A{group_start}:A{row}')
    start=summary['reference_start_row']
    put(start,1,summary['title'])
    for row,record in enumerate([canonical['summary_headers']]+canonical['summary_rows'],start+1):
        for col,value in enumerate(record,1):
            put(row,col,value)
    snapshot={'sheets':[{'name':canonical['sheet'],'cells':cells,'merges':merges}]}
    return blocks_from_snapshot(snapshot,contract)


def evaluate(path,mode='main'):
    if mode=='main':
        errors=evaluate_blocks(path,main_blocks(),Values)
        return {'hard_task_success':int(not errors),'passed':not errors,'error_count':len(errors),'errors':errors[:30]}
    errors=[];w=load_workbook(path);s=w.active;v=Values(s)
    def check(a,b,label):
        if not equal(a,b):errors.append(f'{label}: expected {b!r}, got {a!r}')
    def cell(r,c):return v.cell(s.cell(r,c).coordinate)
    def matrix(row,col,expected,label):
        for i,rec in enumerate(expected):
            for j,x in enumerate(rec):
                try:check(cell(row+i,col+j),x,f'{label} row {i+1} col {j+1}')
                except Exception as e:errors.append(f'{label} row {i+1} col {j+1}: {e}')
    if len(w.sheetnames)!=1:errors.append('Expected exactly one worksheet')
    d=json.loads((P/'diagnostics/intermediate_contracts.json').read_text(encoding='utf-8'))[mode]
    matrix(1,1,[d['headers']]+d['rows'],mode)
    if any(c.value is not None for c in s._cells.values()
           if c.row>len(d['rows'])+1 or c.column>len(d['headers'])):
        errors.append('Unexpected diagnostic content')
    w.close()
    return {'hard_task_success':int(not errors),'passed':not errors,'error_count':len(errors),'errors':errors[:30]}
if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('submission',nargs='?',default='submission.xlsx');ap.add_argument('--mode',choices=['main','component','classification','oracle_summary'],default='main');a=ap.parse_args()
    try:r=evaluate(a.submission,a.mode)
    except Exception as e:r={'hard_task_success':0,'passed':False,'errors':[str(e)]}
    print(json.dumps(r,indent=2));sys.exit(0 if r['passed'] else 1)
