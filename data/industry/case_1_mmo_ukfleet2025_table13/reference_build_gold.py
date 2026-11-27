from pathlib import Path
import json,csv,zipfile,os
from xml.etree import ElementTree as ET
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
HERE=Path(__file__).parent
URL='https://www.gov.uk/government/statistics/uk-sea-fisheries-annual-statistics-report-2025'
AREAS=['England','Wales','Scotland','Northern Ireland','Islands (a)','Other (b)']
LENGTHS=['8.00m and under','8.01 - 10.00m','10.01 - 12.00m','12.01 - 15.00m','15.01 - 18.00m','18.01 - 24.00m','24.01 - 40.00m','Over 40m']
METRICS=['Number','Gross tonnage','Engine power']
HEAD=['Administration','Vessel length','Number','Gross tonnage (GT)','Engine power (kW)','Average gross tonnage (GT/vessel)','Average engine power (kW/vessel)']
GROUP=['Administration','Vessel length','Fleet statistics','Fleet statistics','Fleet statistics','Per vessel','Per vessel']

def source():
 s=load_workbook(HERE/'input.xlsx',data_only=True).active
 data={};trace=[]
 for i,a in enumerate(AREAS):
  start=6+4*i
  for j,l in enumerate(LENGTHS):
   vals=[s.cell(start+k,3+j).value for k in range(3)]
   assert all(type(v) in (int,float) for v in vals) or vals==['-']*3
   data[a,l]=[0 if v=='-' else v for v in vals]
   for k,v in enumerate(vals):trace.append([a,l,METRICS[k],s.cell(start+k,3+j).coordinate,v,data[a,l][k]])
 return data,trace

def expected():
 data,trace=source();rows=[];base=[]
 for a in AREAS+['Total']:
  for l in LENGTHS+['Total']:
   keys=[(aa,ll) for aa in (AREAS if a=='Total' else [a]) for ll in (LENGTHS if l=='Total' else [l])]
   vals=[sum(data[k][j] for k in keys) for j in range(3)]
   n,t,p=vals;row=[a,l,*vals,t/n if n else None,p/n if n else None];rows.append(row)
   if a!='Total' and l!='Total':base.append(row[:5])
 return rows,base,trace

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
      v.text=str(values[a]);found.add(a)
    b=ET.tostring(root,encoding='utf-8',xml_declaration=True)
   out.writestr(f,b)
 assert found==set(values);os.replace(tmp,path)

def style(s,n,header):
 s.sheet_view.showGridLines=False;s.freeze_panes=f'C{header+1}'
 for c,w in enumerate([22,23,13,21,21,24,24][:n],1):s.column_dimensions[L(c)].width=w
 for r in range(1,header+1):
  s.row_dimensions[r].height=28 if r==1 else 38
  for c in range(1,n+1):
   cell=s.cell(r,c);cell.fill=PatternFill('solid',fgColor='173F59' if r==1 else 'DCE8F0');cell.font=Font(name='Calibri',size=11,bold=True,color='FFFFFF' if r==1 else '173F59');cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
 for r in range(header+1,s.max_row+1):
  s.row_dimensions[r].height=20
  for c in range(1,n+1):
   cell=s.cell(r,c);cell.font=Font(name='Calibri',size=11,color='22634E' if 3<=c<=5 else '222222');cell.alignment=Alignment(horizontal='left' if c<=2 else 'right',vertical='center',wrap_text=c<=2)
   if r%2==0:cell.fill=PatternFill('solid',fgColor='F2F6F8')
   if c>=3:cell.number_format='#,##0' if c<=5 else '#,##0.00'
 s['A1'].comment=Comment('Source: screenshot of UK Sea Fisheries Statistics 2025, Table 1.3. '+URL,'Source')

def main():
 rows,base,trace=expected();w=Workbook();s=w.active;s.title='Fleet Capacity';s.append(['Administration','Vessel length','Fleet statistics',None,None,'Per vessel',None]);s.append([None,None,*HEAD[2:]])
 values={};indices={(r[0],r[1]):i for i,r in enumerate(rows,3)}
 for r,row in enumerate(rows,3):
  a,l,n,t,p,at,ap=row;s.append([a,l,n,t,p,None,None])
  if a=='Total' or l=='Total':
   if a=='Total': refs=[indices[(aa,l)] for aa in AREAS] # grand total uses regional subtotals, never double counts
   else:refs=[indices[(a,ll)] for ll in LENGTHS]
   for c in range(3,6):
    col=L(c);s.cell(r,c,'=SUM('+','.join(f'{col}{rr}' for rr in refs)+')');values[f'{col}{r}']=row[c-1]
  if n:
   for c,num in [(6,'D'),(7,'E')]:s.cell(r,c,f'={num}{r}/C{r}');values[f'{L(c)}{r}']=row[c-1]
 style(s,7,2)
 for rg in ['A1:A2','B1:B2','C1:E1','F1:G1']:s.merge_cells(rg)
 for i,a in enumerate(AREAS+['Total']):
  first=3+9*i;last=first+8;s.merge_cells(start_row=first,start_column=1,end_row=last,end_column=1)
  cell=s.cell(first,1);cell.fill=PatternFill('solid',fgColor='DCE8F0');cell.font=Font(name='Calibri',size=11,bold=True,color='173F59');cell.alignment=Alignment(horizontal='left',vertical='center',wrap_text=True)
  for r in range(first,last+1):
   if r==last or a=='Total':
    for c in range(2,8):
     cell=s.cell(r,c);cell.fill=PatternFill('solid',fgColor='E1EDF2');cell.font=Font(name='Calibri',size=11,bold=True,color='173F59')
     if r==last:cell.border=Border(top=Side(style='thin',color='8CA7B9'))
 s['C1'].comment=Comment('All totals recomputed from screenshot detail values, not copied from published rounded totals.','Method')
 s['F1'].comment=Comment('Divide each row total by vessel count; blank when count is zero.','Method')
 p=HERE/'gold_output.xlsx';w.save(p);cache(p,values)
 d=HERE/'diagnostics';w=Workbook();s=w.active;s.title='Base detail';s.append(HEAD[:5]);[s.append(row) for row in base];style(s,5,1);w.save(d/'intermediate_reshape_detail.xlsx')
 (HERE/'gold_canonical.json').write_text(json.dumps({'headers':HEAD,'header_paths':GROUP,'rows':rows,'base_rows':base},indent=2)+'\n')
 with (d/'source_trace.csv').open('w',newline='') as f:
  wr=csv.writer(f);wr.writerow(['Administration','Vessel length','Metric','Input cell','Screenshot value','Interpreted numeric value']);wr.writerows(trace)
 cached=load_workbook(p,data_only=True).active
 for a,v in values.items():assert abs(cached[a].value-v)<1e-9
 print('Rows',len(rows),'original fact positions',len(trace),'dash positions',sum(t[4]=='-' for t in trace),'formulas',len(values),'grand total',rows[-1])
if __name__=='__main__':main()
