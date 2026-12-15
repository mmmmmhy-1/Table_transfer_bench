from evaluate import ROOT,evaluate,load_workbook,json,math
from fractions import Fraction
w=load_workbook(ROOT/'input.xlsx',data_only=True)
s=w.active
names=list(next(s.iter_rows(min_row=3,max_row=3,values_only=True)))[1:]
sex=['Male','Female']
ages=[];facts={}
for sheet in w:
    key=sheet.title
    for a,*v in list(sheet.values)[3:]:
        if a in sex:key=a;continue
        if a not in ages:ages.append(a)
        assert key in sex and (a,key) not in facts and len(v)==6 and all(type(i) in (int,float) for i in v)
        facts[a,key]=v
assert len(facts)==14 and len(ages)==7
def checkpoint(name,rows):
    t=load_workbook(ROOT/'diagnostics'/('intermediate_'+name+'.xlsx'),data_only=True).active
    assert list(t.values)[3:]==rows
if len(w.sheetnames)==2:checkpoint('append',[(a,k,*facts[a,k]) for a in ages for k in sex])
g=load_workbook(ROOT/'gold_output.xlsx',data_only=True).active
B=g.title=='Gender Comparison'
expected=[]
if B:
    paired=[]
    for a in ages:
        m,f=[facts[a,k] for k in sex]
        for j,name in enumerate(names):
            p,q=Fraction(m[j],sum(m)),Fraction(f[j],sum(f))
            paired.append((a,name,m[j],f[j]))
            expected.append([a if j==0 else None,name,m[j],float(p),f[j],float(q),float((q-p)*100)])
    checkpoint('paired',paired)
else:
    counts=[]
    for a,group in [(x,[x]) for x in ages]+[('15-64 years',ages[:5]),('65+ years',ages[5:]),('Total 15+',ages)]:
        for k in sex+['Both sexes']:
            v=[sum(facts[x,y][i] for x in group for y in (sex if k=='Both sexes' else [k])) for i in range(6)]
            counts.append((a,k,*v))
            expected.append([a if k=='Male' else None,k,sum(v)]+[z for n in v for z in (n,float(Fraction(n,sum(v))))])
    checkpoint('counts',counts)
for data in [list(g.values)[4:],json.loads((ROOT/'gold_canonical.json').read_text())['table'][2:]]:
    assert len(data)==len(expected)
    for line,row in zip(data,expected):
        assert len(line)==len(row)
        for x,y in zip(line,row):
            assert math.isclose(x,y,abs_tol=1e-10) if isinstance(y,float) else x==y,(x,y)
result=evaluate(ROOT/'gold_output.xlsx')
assert result['hard_task_success'],result
print('PASS: input, checkpoints, independent counts and fractions, canonical, Gold')
