from evaluate import ROOT,load_workbook,json,math,evaluate,marked,re
from decimal import Decimal
w=load_workbook(ROOT/'input.xlsx',data_only=True)
g=load_workbook(ROOT/'gold_output.xlsx',data_only=True).active
d=load_workbook(next((ROOT/'diagnostics').glob('*.xlsx')),data_only=True).active
ref=json.loads((ROOT/'gold_canonical.json').read_text())
mode={'Spending Mix':'A','Income and Spending':'B','Income Detail':'C'}[g.title]
def verify(s,i,values,flags=()):
    row=s[i][:len(values)]
    assert len(row)==len(values)
    for j,(cell,y) in enumerate(zip(row,values),1):
        x=cell.value
        if isinstance(y,(int,float)):assert type(x) in (int,float) and math.isclose(x,y,abs_tol=1e-10,rel_tol=1e-12),(cell.coordinate,x,y)
        else:assert x==y,(cell.coordinate,x,y)
        assert marked(cell)==(j in flags),(cell.coordinate,cell.number_format)
def key(x):return ' '.join(x.split())
if mode in 'AB':
    tabs=[]
    for s in w:
        keys=[key(t.value) for t in s[3][1:]]
        assert len(set(keys))==10
        tabs.append({k:[s.cell(i,j) for i in range(4,s.max_row+1)] for j,k in enumerate(keys,2)})
    for i,k in enumerate(tabs[0]):
        cells=[cell for tab in tabs for cell in tab[k]]
        raw=[t.value for t in cells]
        verify(d,i+4,[k]+raw,[j+2 for j,t in enumerate(cells) if marked(t)])
        if mode=='A':
            total=sum(raw)
            verify(g,5+i,[k,total]+[a for v in raw for a in (v,v/total)],[j*2+3 for j,t in enumerate(cells) if marked(t)])
        else:
            income=sum(raw[4:11]);spend=sum(raw[11:]);people=raw[2]
            verify(g,i+5,[k]+raw[:4]+[income,spend,income-spend,spend/income,income/people,spend/people,raw[4]/income,raw[13]/income]+raw[4:],[14+j for j,t in enumerate(cells[4:]) if marked(t)])
    if mode=='A':
        for i in range(14):
            ratios=[s.cell(i+4,col).value/sum(s.cell(j,col).value for j in range(4,18)) for col in (3,11)]
            verify(g,i+18,[s.cell(i+4,1).value,*ratios,(ratios[1]-ratios[0])*100])
else:
    s=w.active;stack={};n=0;seen=set()
    for i in range(4,s.max_row+1):
        if s.cell(i+1,1).value!='Mean':continue
        level=int(s.cell(i,1).alignment.indent)//2
        stack[level]=s.cell(i,1).value
        path=[stack[k] if k<=level else None for k in range(1,5)]
        for j in range(2,11):
            k=key(s.cell(3,j).value);low,high={'Less than $15,000':(None,14999),'$200,000 and more':(200000,None)}.get(k,(None,None))
            if low==high:low,high=map(int,re.findall('[0-9]+',k.replace(',','')))
            cells=[s.cell(i+p,j) for p in range(1,5)];nums=[t.value for t in cells]
            verify(d,n+4,path+[k]+nums,[6+u for u,t in enumerate(cells) if marked(t)])
            converted=[float(Decimal(str(t))/100) if u in (1,3) and isinstance(t,(float,int)) else t for u,t in enumerate(nums)]
            verify(g,n+4,path+[low,high]+converted,[7+u for u,t in enumerate(cells) if marked(t)])
            seen.add(tuple(path+[k]));n+=1
    assert n==len(seen)==900
assert (ROOT/'instruction_guided.txt').read_text().split('\n\n',1)[1]==(ROOT/'instruction.txt').read_text()
res=evaluate(ROOT/'gold_output.xlsx')
assert res['hard_task_success'],res
print('PASS',mode,'input recomputation, warning locations, checkpoint, prompts, Gold and canonical')
