"""Independently reconcile imported gold values with the supplied source workbooks."""
from collections import defaultdict
from datetime import date
from math import isclose
from openpyxl import load_workbook


def compare(actual, expected, tol=1e-8):
    assert len(actual) == len(expected), (len(actual), len(expected))
    for i, (left, right) in enumerate(zip(actual, expected)):
        assert len(left) == len(right), (i, left, right)
        for a, b in zip(left, right):
            assert (isclose(a, b, rel_tol=1e-10, abs_tol=tol)
                    if type(a) in (int, float) and type(b) in (int, float)
                    else a == b), (i, a, b)


def ratio(a, b):
    return a / b if type(a) in (int, float) and type(b) in (int, float) and b else None


def check_fire_time(key, raw, gold):
    facts = {(r[0], r[1]): r[2:] for r in raw[1:]}
    years = sorted({year for year, _ in facts})
    with_label = 'with casualties and/or rescues'
    without_label = 'without casualties and/or rescues'
    rows = []
    groups = []
    for year in years:
        w, u = facts[year, with_label], facts[year, without_label]
        n = w[0] + u[0]
        total = (n, *( (w[0] * a + u[0] * b) / n for a, b in zip(w[1:], u[1:])))
        groups.append((total, w, u))
        if 'annual' not in key:
            continue
        total = facts[year, 'Dwellings']
        n, weight, other = total[0], w[0], u[0]
        t, tw, tu = (x[1] * 86400 for x in (total, w, u))
        rows.append([year,n,weight,other,t,tw,tu,weight/n,tw-tu,
                     t/rows[-1][4]-1 if rows else None,n/rows[-1][1]-1 if rows else None])
    if rows:
        compare(gold[1:17], rows)
        summary=[]
        for i in range(0,len(rows),4):
            part=rows[i:i+4]
            n,w,u=(sum(r[j] for r in part) for j in (1,2,3))
            summary.append([f'{part[0][0]} – {part[-1][0]}',n,w/n,
                            sum(r[1]*r[4] for r in part)/n,
                            sum(r[2]*r[5] for r in part)/w-sum(r[3]*r[6] for r in part)/u])
        compare([r[:5] for r in gold[20:]],summary)
    else:
        expected=[[record[group][metric] * (86400 if metric else 1) for record in groups]
                  for metric in (1,2,3,4,0) for group in range(3)]
        compare([r[2:] for r in gold[1:]],expected,tol=0.000500000001)


def check_fire_population(key, raw, gold):
    records=defaultdict(dict)
    for year,name,code,metro,urban,status,n in raw[1:]:
        records[(metro,urban,name,code)][year,status]=n
    if 'regional_control' in key:
        nwfc={year_status:sum(vals[year_status] for (_,_,name,_),vals in records.items()
                             if name in {'Greater Manchester','Lancashire','Cumbria','Cheshire'})
              for year_status in next(iter(records.values()))}
        records['Non-metropolitan','Urban','North West Fire Control','NWFC']=nwfc
    def get(keys):
        detail=[]
        for year in (2011,2021):
            a,b=(sum(records[k][year,s] for k in keys) for s in ('Disabled','Not Disabled'))
            detail.extend([a,b,a+b,a/(a+b)])
        return detail
    all_keys=list(records)
    if 'regional_control' in key:
        keys=sorted(all_keys,key=lambda k:(k[3]=='NWFC',k[2].lower()))
        expected=[]
        for k in keys:
            a=get([k]);expected.append([*k,*a,a[6]/a[2]-1,100*(a[7]-a[3])])
        compare(gold[2:],expected)
        return
    levels=['Urban','Intermediate urban','Intermediate rural','Majority rural']
    retained=[k for k in all_keys if k[3]!='NWFC']
    expected=[]
    for metro in ('Metropolitan','Non-metropolitan'):
        metro_keys=[k for k in retained if k[0]==metro]
        for level in levels:
            group=sorted((k for k in metro_keys if k[1]==level),key=lambda k:k[2].lower())
            expected.extend([k[2],k[3],*get([k])] for k in group)
            if group:expected.append(['Subtotal',None,*get(group)])
        expected.append(['Metro subtotal',None,*get(metro_keys)])
    expected.append(['Grand total',None,*get(retained)])
    nwfc=next(k for k in all_keys if k[3]=='NWFC')
    expected.append([nwfc[2],nwfc[3],*get([nwfc])])
    compare([r[2:] for r in gold[2:]],expected)


def check_nsf(key, sheet, gold):
    cells=list(sheet.values)
    if 'normalization' in key:
        labels=cells[3][2::2]
        details=[]
        by_group=defaultdict(lambda:[0]*len(labels))
        national=[0]*len(labels)
        for i,r in enumerate(cells[5:],6):
            level=sheet.cell(i,1).alignment.indent
            if level==1:
                group=r[0]
            if level==2:
                nums=r[2::2]
                details.append((group,r[0],nums))
                for j,n in enumerate(nums):
                    by_group[group][j]+=n;national[j]+=n
        expected=[[g,n,labels[i],v,ratio(v,sum(xs)),ratio(v,by_group[g][i]),ratio(v,national[i])]
                  for g,n,xs in details for i,v in enumerate(xs)]
        compare(gold[1:127],expected)
        compare([r[:4] for r in gold[131:]],
                [[g,labels[i],n,ratio(n,sum(vals))] for g,vals in by_group.items() for i,n in enumerate(vals)])
        return
    if 'population' in key:
        count=4
        depth=3
    else:
        count=6
        depth=2
    headers, *data=cells
    # The root row was removed from the source. Restore it independently from descendants.
    full=[[gold[depth][0], *([None]*count)], *data]
    levels=[0,*[int(sheet.cell(i,1).alignment.indent) for i in range(2,len(cells)+1)]]
    for i in reversed(range(len(full))):
        if i+1==len(full) or levels[i+1]<=levels[i]:
            continue
        child=[]
        for j in range(i+1,len(full)):
            if levels[j]<=levels[i]:break
            if levels[j]==levels[i]+1:child.append(full[j])
        full[i]=[full[i][0],*(sum(nums) if (nums:=[r[k] for r in child if type(r[k]) in (int,float)]) else 'ne'
                                  for k in range(1,count+1))]
    expected=[]
    if count==6:
        for label,*v in full:
            total=sum(v)
            vals=[*v,v[0]+v[1],sum(v[2:5])]
            expected.append([label,total,*[x for n in vals for x in (n,ratio(n,total))]])
    else:
        def combine(a,b):
            return a+b if type(a) in (int,float) and type(b) in (int,float) else 'ne'
        root=full[0][1:]
        root=[combine(*root[:2]),*root]
        for label,m,d,p,n in full:
            total=combine(m,d)
            expected.append([label,*[val for a,b in zip([total,m,d,p,n],root) for val in (a,ratio(a,b))],
                             ratio(d,total),ratio(p,d),ratio(n,p)])
    compare(gold[depth:],expected)


def check_sales(key, book, gold):
    raw=list(book.active.values)
    if 'hierarchical' in key:
        detail=[]
        for row in raw[2:]:
            if row[0] is not None:region=row[0]
            if row[1] is None or row[1]=='Subtotal':continue
            detail.extend((region,row[1],channel,row[j],row[j+1]) for j,channel in zip((2,4,6),('Online','Partner','Retail')) if row[j] is not None)
        tot={g:(sum(v[3] for v in detail if v[0]==g),sum(v[4] for v in detail if v[0]==g))
             for g in {v[0] for v in detail}}
        compare(gold[1:63],[[_g,p,c,u,r,ratio(r,u),ratio(r,tot[_g][1])] for _g,p,c,u,r in sorted(detail)])
        compare([r[:3] for r in gold[67:]],[[g,*tot[g]] for g in sorted(tot)])
        return
    if 'catalogue' in key:
        price={p:v for p,v in list(book['Product Catalogue'].values)[1:]}
        assert len(price)==book['Product Catalogue'].max_row-1
        facts=[(region,p,channel,units,units*price[p]) for _,region,p,channel,units in raw[1:]]
        regions=sorted({r[0] for r in facts}); products=sorted(price)
        def totals(sequence):
            return sum(r[3] for r in sequence),sum(r[4] for r in sequence)
        grand_rev=totals(facts)[1]
        expected=[]
        for product in [*products,'Grand Total']:
            items=[r for r in facts if r[1]==product or product=='Grand Total']
            t=totals(items)
            expected.append([product,*[v for region in regions for v in totals([r for r in items if r[0]==region])],*t,t[1]/grand_rev])
        compare(gold[2:11],expected)
        summary=[]
        for region in regions:
            units,revenue=totals([r for r in facts if r[0]==region])
            summary.append([region,units,revenue,revenue/units])
        compare([r[:4] for r in gold[15:]],summary)
        return
    facts=[]
    for when,region,product,channel,units,price in raw[1:]:
        when=date.fromisoformat(when)
        facts.append((when.year*4+(when.month-1)//3,region,channel,units,units*price))
    quarters=range(min(r[0] for r in facts),max(r[0] for r in facts)+1)
    regions=sorted({r[1] for r in facts});channels=sorted({r[2] for r in facts})
    all_revenue=sum(r[4] for r in facts)
    def line(items):
        values=[v for q in quarters for v in (sum(r[4] for r in items if r[0]==q),sum(r[3] for r in items if r[0]==q))]
        revenue=sum(values[::2]);units=sum(values[1::2])
        return [*values,revenue,units,revenue/all_revenue]
    result=[]
    for region in regions:
        items=[r for r in facts if r[1]==region]
        result.extend([chan,*line([r for r in items if r[2]==chan])] for chan in channels)
        result.append(['Subtotal',*line(items)])
    result.append([None,*line(facts)])
    compare([r[1:] for r in gold[3:24]],result)
    totals={q:sum(r[4] for r in facts if r[0]==q) for q in quarters}
    compare([r[:6] for r in gold[28:]],[
        [q//4,f'Q{q%4+1}',totals[q],sum(r[3] for r in facts if r[0]==q),
         (totals[q]/totals[q-1]-1) if totals.get(q-1) else None,
         (totals[q]/totals[q-4]-1) if totals.get(q-4) else None] for q in quarters])


def verify(case):
    input_book=load_workbook(case/'input.xlsx',data_only=True)
    gold_book=load_workbook(case/'gold_output.xlsx',data_only=True)
    try:
        gold=list(gold_book.active.values)
        raw=list(input_book.active.values)
        key=case.name
        if 'fire1002' in key:check_fire_time(key,raw,gold)
        elif 'fire1108' in key:check_fire_population(key,raw,gold)
        elif 'nsf27303' in key:check_nsf(key,input_book.active,gold)
        else:check_sales(key,input_book,gold)
    finally:
        input_book.close();gold_book.close()
