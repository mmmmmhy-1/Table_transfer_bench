from pathlib import Path
import csv,json,zipfile,os,re
from xml.etree import ElementTree as ET
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
HERE=Path(__file__).parent
URL='https://www.fdic.gov/quarterly-banking-profile/quarterly-banking-profile-q1-2026'
HEAD=['Asset Group','Year','Q1','Q2','Q3','Q4','Q1','Q2','Q3','Q4','Mean Quarterly NIM (%)']
GROUPS=['Dimensions','Quarterly NIM (%)','YoY Change (bps)','Annual Statistics']
BASE=['Asset Group','Year','Q1','Q2','Q3','Q4']

def source():
 s=load_workbook(HERE/'input.xlsx',data_only=True).active
 groups=[' '.join(s.cell(6,c).value.split()) for c in range(3,9)]
 data={}; trace=[]
 for r in range(8,s.max_row+1):
  if s.cell(r,1).value is None:continue
  y,q=int(s.cell(r,1).value),int(s.cell(r,2).value)
  for c,g in enumerate(groups,3):
   v=s.cell(r,c).value;assert type(v) in (int,float);k=(g,y,q);assert k not in data;data[k]=v;trace.append([g,y,q,s.cell(r,c).coordinate,v])
 assert len(data)==486 and len(groups)==6
 return groups,data,trace

def expected():
 groups,d,trace=source(); rows=[]; base=[]
 for g in groups:
  for y in sorted({k[1] for k in d}):
   v=[d.get((g,y,q)) for q in range(1,5)];prev=[d.get((g,y-1,q)) for q in range(1,5)]
   base.append([g,y,*v]);rows.append([g,y,*v,*[(a-b)*100 if a is not None and b is not None else None for a,b in zip(v,prev)],sum(v)/4 if all(a is not None for a in v) else None])
 return groups,rows,base,trace

def style(s,n,header):
 s.sheet_view.showGridLines=False;s.freeze_panes=f'C{header+1}'
 s.column_dimensions['A'].width=37;s.column_dimensions['B'].width=11
 for c in range(3,n+1):s.column_dimensions[L(c)].width=14 if c!=11 else 28
 for r in range(1,header+1):
  s.row_dimensions[r].height=27
  for c in range(1,n+1):
   cell=s.cell(r,c);cell.fill=PatternFill('solid',fgColor='173D57' if r==1 else 'DCE8EF');cell.font=Font(name='Calibri',bold=True,color='FFFFFF' if r==1 else '173D57',size=11);cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
 for r in range(header+1,s.max_row+1):
  s.row_dimensions[r].height=20
  for c in range(1,n+1):
   cell=s.cell(r,c);cell.font=Font(name='Calibri',size=11,color='21644C' if 3<=c<=6 else '222222');cell.alignment=Alignment(horizontal='left' if c==1 else 'right',vertical='center',wrap_text=c==1)
   if r%2==0:cell.fill=PatternFill('solid',fgColor='F0F5F8')
   if 3<=c<=6 or c==11:cell.number_format='0.00"%"'
   elif 7<=c<=10:cell.number_format='0.00;[Red](0.00);0.00'
 s['A1'].comment=Comment('Source: FDIC Quarterly Banking Profile, Q1 2026. '+URL,'Source')

def cache(path,values):
 ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'};tmp=path.with_suffix('.tmp');found=set()
 with zipfile.ZipFile(path) as src,zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as out:
  for f in src.infolist():
   b=src.read(f.filename)
   if f.filename=='xl/worksheets/sheet1.xml':
    root=ET.fromstring(b)
    for c in root.findall('.//m:c',ns):
     a=c.get('r')
     if a in values:
      assert c.find('m:f',ns) is not None;v=c.find('m:v',ns)
      if v is None:v=ET.SubElement(c,'{'+ns['m']+'}v')
      v.text=repr(values[a]);found.add(a)
    b=ET.tostring(root,encoding='utf-8',xml_declaration=True)
   out.writestr(f,b)
 assert found==set(values);os.replace(tmp,path)

def main():
 groups,rows,base,trace=expected();w=Workbook();s=w.active;s.title='Annual NIM';s.append(['Dimensions',None,'Quarterly NIM (%)',None,None,None,'YoY Change (bps)',None,None,None,'Annual Statistics']);s.append(HEAD)
 vals={}
 for r,row in enumerate(rows,3):
  s.append(row[:6]+[None]*5)
  for c in range(7,11):
   if row[c-1] is not None:
    q=L(c-4);s.cell(r,c,f'=({q}{r}-{q}{r-1})*100');vals[f'{L(c)}{r}']=row[c-1]
  if row[10] is not None:s.cell(r,11,f'=AVERAGE(C{r}:F{r})');vals[f'K{r}']=row[10]
 for rg in ['A1:B1','C1:F1','G1:J1']:s.merge_cells(rg)
 style(s,11,2)
 for i,g in enumerate(groups):
  first=3+i*21;last=first+20;s.merge_cells(start_row=first,start_column=1,end_row=last,end_column=1);s.cell(first,1).fill=PatternFill('solid',fgColor='DCE8EF');s.cell(first,1).font=Font(name='Calibri',bold=True,color='173D57',size=11);s.cell(first,1).alignment=Alignment(horizontal='left',vertical='center',wrap_text=True)
  for c in range(1,12):s.cell(first,c).border=Border(top=Side(style='thin',color='9AB5C4'))
 s['C1'].comment=Comment('Stored in percentage points, e.g. 3.25 means 3.25%. The percent sign is literal display only.','Unit');s['G1'].comment=Comment('Same group and quarter, current minus previous year, multiplied by 100.','Definition');s['K1'].comment=Comment('Arithmetic mean of four quarterly NIM values, not an official annual weighted NIM.','Definition')
 p=HERE/'gold_output.xlsx';w.save(p);cache(p,vals)
 d=HERE/'diagnostics';d.mkdir(exist_ok=True);w=Workbook();s=w.active;s.title='Base Panel';s.append(BASE)
 for row in base:s.append(row)
 style(s,6,1);w.save(d/'intermediate_reshape_panel.xlsx')
 (HERE/'gold_canonical.json').write_text(json.dumps({'headers':HEAD,'groups':GROUPS,'rows':rows,'base_headers':BASE,'base_rows':base},indent=2,ensure_ascii=False)+'\n')
 with (d/'source_trace.csv').open('w',newline='',encoding='utf-8') as f:
  wr=csv.writer(f);wr.writerow(['Asset Group','Year','Quarter','Source cell','NIM (percentage points)']);wr.writerows(trace)
 cached=load_workbook(p,data_only=True).active
 for a,v in vals.items():assert abs(cached[a].value-v)<1e-10
 assert len(vals)==582
 print('Gold:',len(rows),'rows,',len(vals),'derived formulas;',len(trace),'source observations')
if __name__=='__main__':main()
