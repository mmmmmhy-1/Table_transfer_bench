from pathlib import Path
import openpyxl as x, json, shutil, hashlib, csv, zipfile, math, sys
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
from datetime import datetime
P=Path('/mnt/data/HLPI401_V22/data/economy/case_2_statsnz_hlpi2026q3_table401')
SRC=Path('/mnt/data/household-living-costs-price-indexes-september-2026-quarter-4.01.xlsx')
URL='https://www.stats.govt.nz/information-releases/household-living-costs-price-indexes-september-2026-quarter/'
# this file may be called as standalone reference builder in the case directory
if (Path(__file__).parent/'input.xlsx').exists():
 P=Path(__file__).parent; SRC=P/'input.xlsx'
else: shutil.copy2(SRC,P/'input.xlsx')
s=x.load_workbook(SRC,data_only=True).active
cs=list(range(3,28,2)); qs=[]
for c in cs:
 d=s.cell(7,c).value; assert isinstance(d,datetime) and d.month in (3,6,9,12); qs.append((2000+d.day,d.month//3))
assert qs==[(2023+i//4,(i%4)+1) for i in range(2,15)] or qs==[(2023+(i+2)//4,(i+2)%4+1) for i in range(13)]
rows=[]; stack={}; by={}
for r in range(8,69):
 raw=s.cell(r,1).value; sid=s.cell(r,2).value; name=raw.strip(); level=0 if name=='All groups' else 1+(len(raw)-len(raw.lstrip()))//4
 assert level in (0,1,2,3) and sid not in by
 parent=stack[level-1]['id'] if level>1 else None
 group=stack[1]['group'] if level>1 else name
 if parent: assert sid.startswith(parent) and sid!=parent
 vals=[s.cell(r,c).value for c in cs]; assert all(type(v) in (int,float) and v>0 for v in vals)
 qoq=vals[-1]/vals[-2]-1; yoy=vals[-1]/vals[-5]-1
 obj={'group':group,'item':name,'level':level,'id':sid,'parent':parent,'indexes':vals,'qoq':qoq,'yoy':yoy,'gap':(yoy-by[parent]['yoy'])*100 if parent else None,'source_row':r}
 rows.append(obj);by[sid]=obj;stack[level]=obj
assert len(rows)==61 and sum(o['parent'] is not None for o in rows)==48
assert len({o['id'] for o in rows})==61
J=lambda f,o: f.write_text(json.dumps(o,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
fields=['Group','Item','Level','Series ID','Parent Series ID']
labels=fields+[f'Q{q}' for y,q in qs]+['QoQ (%)','YoY (%)','Parent YoY Gap (pp)']
parents=['Category hierarchy']*5+[str(y) for y,q in qs]+['Derived indicators']*3
header_merges=['A1:E1','F1:G1','H1:K1','L1:O1','P1:R1','S1:U1']
# Determine group spans from source order, merge only repeated group identity.
group_merges=[];start=3
for i in range(1,len(rows)+1):
 if i==len(rows) or rows[i]['group']!=rows[i-1]['group']:
  end=i+2
  if end>start: group_merges.append(f'A{start}:A{end}')
  start=end+1
canon={'sheet':'Price index analysis','headers':labels,'parents':parents,'quarter_keys':[f'{y} Q{q}' for y,q in qs],'header_merges':header_merges,'group_merges':group_merges,'rows':rows}
J(P/'gold_canonical.json',canon)
navy='213D5D'; pale='E5EDF6'; teal='E1F0EE'; green='146A52'
wb=x.Workbook(); ws=wb.active;ws.title=canon['sheet'];ws.sheet_view.showGridLines=False;ws.freeze_panes='F3'
for c,v in enumerate(parents,1): ws.cell(1,c,v)
for c,v in enumerate(labels,1): ws.cell(2,c,v)
for ref in header_merges: ws.merge_cells(ref)
for r in (1,2):
 for c in range(1,22):
  a=ws.cell(r,c);a.fill=PatternFill('solid',fgColor=navy if r==1 else pale);a.font=Font(name='Calibri',bold=True,color='FFFFFF' if r==1 else navy,size=11);a.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
ws.row_dimensions[1].height=24;ws.row_dimensions[2].height=34
ws['A1'].comment=Comment('Stats NZ, Table 4.01, Maori Households Group; base June 2014 quarter = 1000. '+URL,'Source')
rowmap={o['id']:i+3 for i,o in enumerate(rows)}; caches={}
for r,o in enumerate(rows,3):
 for c,v in enumerate([o['group'],o['item'],o['level'],o['id'],o['parent']]+o['indexes'],1):
  a=ws.cell(r,c,v);a.font=Font(name='Calibri',size=11,color=green if c>=6 else '24374C',bold=o['level']<=1);a.alignment=Alignment(horizontal='right' if c>=6 else ('center' if c==3 else 'left'),vertical='center',wrap_text=c in (1,2));a.fill=PatternFill('solid',fgColor=pale if o['level']<=1 else ('F6F9FC' if r%2==0 else 'FFFFFF'))
  if c>=6:a.number_format='#,##0'
 ws.row_dimensions[r].height=34 if len(o['item'])>42 else 22
 for col,formula,val in [(19,f'=R{r}/Q{r}-1',o['qoq']),(20,f'=R{r}/N{r}-1',o['yoy']),(21,f'=(T{r}-T{rowmap[o["parent"]]})*100' if o['parent'] else None,o['gap'])]:
  a=ws.cell(r,col,formula);a.font=Font(name='Calibri',size=11,color='000000',bold=o['level']<=1);a.fill=PatternFill('solid',fgColor=teal);a.alignment=Alignment(horizontal='right',vertical='center');a.number_format='0.00%' if col<21 else '0.00" pp"'
  if formula:caches[a.coordinate]=val
for ref in group_merges:
 ws.merge_cells(ref);a=ws[ref.split(':')[0]];a.alignment=Alignment(horizontal='left',vertical='center',wrap_text=True);a.fill=PatternFill('solid',fgColor=pale);a.font=Font(name='Calibri',bold=True,color=navy,size=11)
for c,w in enumerate([31,49,10,15,18]+[11]*13+[14,14,20],1):ws.column_dimensions[L(c)].width=w
wb.save(P/'gold_output.xlsx')
# preserve native XLSX structure; cache all independently calculated formula results in OOXML.
from xml.etree import ElementTree as ET
ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; f=P/'gold_output.xlsx'; tmp=P/'_cached.xlsx'
with zipfile.ZipFile(f) as a,zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as b:
 for n in a.namelist():
  data=a.read(n)
  if n=='xl/worksheets/sheet1.xml':
   root=ET.fromstring(data)
   for cell in root.iter('{'+ns+'}c'):
    if cell.attrib.get('r') in caches:
     v=cell.find('{'+ns+'}v');v=ET.SubElement(cell,'{'+ns+'}v') if v is None else v;v.text=repr(caches[cell.attrib['r']])
   data=ET.tostring(root,encoding='utf-8',xml_declaration=True)
  b.writestr(n,data)
tmp.replace(f)
# Independent business checkpoints, flat, no display-only merges.
def flat(name,headers,values):
 w=x.Workbook();t=w.active;t.title='Data';t.append(headers)
 for vals in values:t.append(vals)
 t.freeze_panes='A2';t.sheet_view.showGridLines=False
 for c in t[1]:c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor=navy);c.alignment=Alignment(wrap_text=True)
 for i,h in enumerate(headers,1):t.column_dimensions[L(i)].width=48 if h in ('Group','Item') else max(15,len(h)+2)
 w.save(P/'diagnostics'/name)
flat('intermediate_hierarchy.xlsx',fields,[[o['group'],o['item'],o['level'],o['id'],o['parent']] for o in rows])
flat('intermediate_growth.xlsx',['Series ID','QoQ (%)','YoY (%)'],[[o['id'],o['qoq'],o['yoy']] for o in rows])
flat('oracle_input.xlsx',['Series ID','Parent Series ID','YoY (%)'],[[o['id'],o['parent'],o['yoy']] for o in rows])
flat('oracle_gap_gold.xlsx',['Series ID','Parent YoY Gap (pp)'],[[o['id'],o['gap']] for o in rows])
with (P/'diagnostics/source_trace.csv').open('w',encoding='utf-8',newline='') as f:
 w=csv.writer(f);w.writerow(['source_sheet','source_cell','series_id','quarter','index'])
 for o in rows:
  for c,(y,q),v in zip(cs,qs,o['indexes']):w.writerow([s.title,f'{L(c)}{o["source_row"]}',o['id'],f'{y} Q{q}',v])
print('rows',len(rows),'values',sum(len(o['indexes']) for o in rows),'formula caches',len(caches),'merges',len(header_merges+group_merges),'petrol',by['SMAO07202'],'all',by['SMAOA'])
