from evaluate import ROOT,load_workbook,json,math,evaluate
from fractions import Fraction
def values(path):
    return list(load_workbook(ROOT/path,data_only=True).active.values)
src=values('input.xlsx')[4:]
check=values('diagnostics/intermediate_subtotals.xlsx')[4:]
gold=values('gold_output.xlsx')[5:]
canonical=json.loads((ROOT/'gold_canonical.json').read_text())['table'][3:]
groups={}
for label,*v in src:
    if all(x is None for x in v):
        assert label not in groups
        groups[label]=rows=[]
    else:
        assert all(type(x) in (int,float) and x>0 for x in v)
        rows.append((label,*v))
assert list(map(len,groups.values()))==[7,4,4,3]
ref=[];inter=[]
for key,rows in groups.items():
    inter.append((key,None,None,None,None))
    subtotal=('Subtotal',*[sum(z) for z in list(zip(*rows))[1:]])
    for i,row in enumerate(rows+[subtotal]):
        inter.append(row)
        name,m,j,n,a=row
        total=sum(row[1:])
        ref.append([key if not i else None,name,total]+[v for x in (m,j+n,j,n,a) for v in (x,float(Fraction(x,total)))])
assert inter==check
for result in [gold,canonical]:
    assert len(result)==len(ref)==22
    for r,expected in zip(result,ref):
        assert len(r)==len(expected)==13
        for x,y in zip(r,expected):
            assert math.isclose(x,y,abs_tol=1e-12) if type(y)==float else x==y,(x,y)
assert evaluate(ROOT/'gold_output.xlsx')['hard_task_success']
assert (ROOT/'instruction_guided.txt').read_text().split('\n\n',1)[1]==(ROOT/'instruction.txt').read_text()
print('PASS: 22 rows, 242 numbers, checkpoint, formula results and prompts')
