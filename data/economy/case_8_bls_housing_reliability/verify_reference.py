from evaluate import ROOT,load_workbook,evaluate,json,math,re
from collections import Counter
from decimal import Decimal
def sheet(name):return load_workbook(ROOT/name,data_only=True).active
s=sheet('input.xlsx');gold=sheet('gold_output.xlsx');wide=sheet('diagnostics/intermediate_wide.xlsx')
ref=json.loads((ROOT/'gold_canonical.json').read_text())
ab='summary' not in ref
items=[]
for i in range(4,1542):
    if s.cell(i+1,1).value!='Mean':continue
    a=s.cell(i,1);level=int(a.alignment.indent/2)
    assert [s.cell(i+j,1).value for j in range(1,6)]==['Mean','Share','SE','RSE','Percent Reporting']
    items.append((a.value,level,[s.cell(i+j,2).value for j in range(1,6)]))
assert len(items)==242 and max(t[1] for t in items)==8
def check(row,expected):
    assert len(row)==len(expected)
    for x,y in zip(row,expected):
        if type(y) in (int,float):assert math.isclose(x,y,abs_tol=1e-12,rel_tol=1e-12),(x,y)
        else:assert x==y,(x,y)
def clean(x):return re.sub(r'\s*\[(I|D)\]$','',x).strip()
def rate(x):return float(Decimal(str(x))/100) if type(x) in (int,float) else x
paths=set();counts=Counter();spans=set()
for i,(raw,k,vals) in enumerate(items):
    parent=None;chain=[]
    for j in range(i-1,-1,-1):
        if items[j][1]<k-len(chain):
            if parent is None:parent=j
            chain.insert(0,items[j][0])
    assert len(chain)==k-1
    paths.add(tuple(chain+[raw]))
    path=' > '.join(chain) or None
    check([c.value for c in wide[i+5]],[raw,*vals,path])
    m,share,se,rse,pr=vals
    if ab:
        stop=next((j for j in range(i+1,len(items)) if items[j][1]<=k),len(items))
        if stop>i+1:spans.add((i+5,9+k,stop+4,9+k))
        code=re.search(r'\[([ID])\]$',raw)
        ratio=None if parent is None or m=='d/' else float(Decimal(str(m))/Decimal(str(items[parent][2][0])))
        expected=[clean(raw),code[1] if code else None,k,m,rate(share),ratio,se,rate(rse),rate(pr)]+[None]*(k-1)+[clean(raw)]+[None]*(8-k)
    else:
        label='No data reported' if rse=='d/' else 'Use with caution' if rse>=25 else 'Standard'
        counts[label]+=1
        expected=[raw,*vals,label,path]
    check([t.value for t in gold[i+5]],expected)
    check(ref['main']['data'][i+2],expected)
assert len(paths)==242
if ab:
    assert spans=={(x.min_row,x.min_col,x.max_row,x.max_col) for x in gold.merged_cells.ranges if x.min_row>=5}
else:
    assert sum(counts.values())==242
    counts['Total']=242
    for i,key in enumerate(['Standard','Use with caution','No data reported','Total']):
        exp=[key,counts[key],counts[key]/242]
        check([t.value for t in gold[250+i]][:3],exp);check(ref['summary']['data'][2+i],exp)
    print(counts)
assert (ROOT/'instruction_guided.txt').read_text().split('\n\n',1)[1]==(ROOT/'instruction.txt').read_text()
result=evaluate(ROOT/'gold_output.xlsx')
assert result['hard_task_success'],result
print('PASS: all 242 source paths, measures, checkpoint, Gold caches, canonical values and prompts')
