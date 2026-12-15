from pathlib import Path
from openpyxl import load_workbook
from decimal import Decimal
from math import isclose
from evaluate import evaluate
ROOT=Path(__file__).resolve().parent
def main():
    w=load_workbook(ROOT/'input.xlsx',data_only=True)
    source={}; filings={}
    for s in w:
        y=int(s.title[-4:]); source[y]={}
        filings[y]=[s.cell(4,c).value for c in (3,5,7)]
        for row in list(s.values)[5:]:
            item,no,*vals=row; key=(item,no); assert key not in source[y];source[y][key]=vals
    assert set(source)=={2011,2012,2013};assert all(set(x)==set(source[2011]) for x in source.values())
    s=load_workbook(ROOT/'gold_output.xlsx',data_only=True).active
    for i in range(3):
        for j,y in enumerate((2011,2012,2013)):
            assert s.cell(5,3+8*i+(0 if j==0 else 2+3*(j-1))).value==filings[y][i]
    for row in list(s.values)[6:]:
        key=tuple(row[:2]); vals=row[2:]
        for i in range(3):
            offset=0
            for y in (2011,2012,2013):
                f,a=source[y][key][2*i:2*i+2]; assert vals[i*8+offset]==f and vals[i*8+offset+1]==a
                if y>2011:
                    prev=source[y-1][key][2*i+1]; expected=None if a is None or prev in (None,0) else float((Decimal(str(a))-Decimal(str(prev)))/Decimal(str(prev)))
                    got=vals[i*8+offset+2];assert got is None if expected is None else isclose(got,expected,rel_tol=1e-12,abs_tol=1e-10)
                offset+=2 if y==2011 else 3
    mid=load_workbook(ROOT/'diagnostics/intermediate_integrate.xlsx',data_only=True).active
    seen=set()
    for y,item,no,*vals in list(mid.values)[1:]:
        if y is None and item is None and no is None and all(v is None for v in vals): continue
        key=(item,no); assert (y,key) not in seen;seen.add((y,key));assert vals==source[y][key]
    assert len(seen)==sum(map(len,source.values()))
    f=load_workbook(ROOT/'diagnostics/intermediate_integrate.xlsx',data_only=True)['Filing Counts']
    assert {row[0]:list(row[1:]) for row in list(f.values)[1:]}==filings
    assert evaluate(ROOT/'gold_output.xlsx')['hard_task_success']==1
    print('PASS: independently reconciled source facts, derived rates, and consolidated checkpoint')
if __name__=='__main__':main()
