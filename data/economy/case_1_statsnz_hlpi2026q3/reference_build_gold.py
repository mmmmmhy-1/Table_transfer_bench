from pathlib import Path
from datetime import datetime
from decimal import Decimal
import json,csv,zipfile,xml.etree.ElementTree as ET, tempfile
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
ROOT=Path(__file__).resolve().parent
URL='https://www.stats.govt.nz/information-releases/household-living-costs-price-indexes-september-2026-quarter/'
GROUPS=[('Household groups',2,5),('Income quintiles',6,10),('Expenditure quintiles',11,15),('Derived cost gaps (pp)',16,19)]
GAPS=['Income Gap','Expenditure Gap','Superannuitant Gap','Beneficiary Gap']
PAIRS=[(6,10),(11,15),(5,2),(3,2)]
def dump(path,data): path.write_text(json.dumps(data,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
def parse_quarter(v):
    assert isinstance(v,datetime) and v.month in (3,6,9,12) and 0<=v.day<=99
    return f'{2000+v.day} Q{v.month//3}'
def build():
    src=load_workbook(ROOT/'input.xlsx'); s=src['Sheet1']; cols=list(range(3,28,2)); labels=[s.cell(r,1).value for r in range(8,22)]; ids=[s.cell(r,2).value for r in range(8,22)]
    quarters=[parse_quarter(s.cell(7,c).value) for c in cols]; assert quarters==[f'{y} Q{q}' for y in range(2023,2027) for q in range(1,5) if (y,q)>=(2023,3) and (y,q)<=(2026,3)]
    data=[[s.cell(r,c).value for r in range(8,22)] for c in cols]; assert all(isinstance(v,(float,int)) for row in data for v in row)
    # Preserve the source layout and all workbook content except the date anchors.
    for c,q in zip(cols,quarters): s.cell(7,c).value=q;s.cell(7,c).number_format='General'
    src.save(ROOT/'diagnostics/intermediate_normalize_quarters.xlsx')
    wb=Workbook(); w=wb.active; w.title='Living Costs Comparison'; w.sheet_view.showGridLines=False; w.freeze_panes='B3'; w.merge_cells('A1:A2');w['A1']='Quarter'
    for name,a,b in GROUPS: w.merge_cells(start_row=1,start_column=a,end_row=1,end_column=b);w.cell(1,a,name)
    for c,(label,code) in enumerate(zip(labels,ids),2):
        w.cell(2,c,f'{label}\nHPIQ.{code}');w.cell(2,c).comment=Comment(f'Source: Stats NZ Table 1.03\n{URL}\nAnnual percentage change; stored in percentage points.','Source')
    for c,name in enumerate(GAPS,16):w.cell(2,c,name)
    w['A1'].comment=Comment('Quarter labels reconstructed using displayed month and two-digit year encoded in the day field. Source: '+URL,'Source')
    canon=[];cache={}
    for r,(q,values) in enumerate(zip(quarters,data),3):
        w.cell(r,1,q); computed=[]
        for c,v in enumerate(values,2):w.cell(r,c,v);w.cell(r,c).number_format='0.0"%"'
        for c,(a,b) in enumerate(PAIRS,16):
            v=float(Decimal(str(w.cell(r,a).value))-Decimal(str(w.cell(r,b).value)));computed.append(v)
            w.cell(r,c,f'={L(a)}{r}-{L(b)}{r}');w.cell(r,c).number_format='0.0" pp"';cache[f'{L(c)}{r}']=v
        canon.append({'quarter':q,'rates_pct':dict(zip(ids,values)),'gaps_pp':dict(zip(GAPS,computed))})
    for r in (1,2):
        for c in range(1,20):
            x=w.cell(r,c);x.fill=PatternFill('solid',fgColor='17365D' if r==1 else 'E4EDF7');x.font=Font(name='Calibri',size=11,bold=True,color='FFFFFF' if r==1 else '17365D');x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    for r in range(3,16):
        w.row_dimensions[r].height=22
        for c in range(1,20):
            x=w.cell(r,c);x.font=Font(name='Calibri',size=11,color='16704A' if 2<=c<=15 else '202D3D',bold=c==1);x.fill=PatternFill('solid',fgColor=('EFF5F9' if r%2==0 else 'FFFFFF') if c<16 else ('E7F4F0' if r%2==0 else 'F3FAF7'));x.alignment=Alignment(horizontal='left' if c==1 else 'right',vertical='center');
            if c in (2,6,11,16):x.border=Border(left=Side(style='thin',color='B3C9DA'))
    w.row_dimensions[1].height=24;w.row_dimensions[2].height=60
    for c in range(1,20):w.column_dimensions[L(c)].width=15 if c==1 else 19 if c<=15 else 22
    w.sheet_properties.pageSetUpPr.fitToPage=True;w.print_options.horizontalCentered=True;w.page_setup.orientation='landscape';w.page_setup.fitToWidth=1;w.page_setup.fitToHeight=1;w.print_area='A1:S15'
    path=ROOT/'gold_output.xlsx';wb.save(path)
    # Cache exact independently computed results without changing the formula or styles.
    ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with zipfile.ZipFile(path) as z: files={name:z.read(name) for name in z.namelist()}
    import re
    xml=files['xl/worksheets/sheet1.xml'].decode()
    for cell,v in cache.items():
        pat=rf'(<c\b[^>]*\br="{cell}"[^>]*>.*?<f>.*?</f>)<v></v>(</c>)'
        xml,n=re.subn(pat,lambda m:m[1]+f'<v>{v}</v>'+m[2],xml,flags=re.S);assert n==1,cell
    files['xl/worksheets/sheet1.xml']=xml.encode()
    with zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as z:
        for n,b in files.items():z.writestr(n,b)
    dump(ROOT/'gold_canonical.json',{'source':URL,'rows':canon,'rate_unit':'percentage points (3.0 means 3.0%)','gap_unit':'percentage points','series':dict(zip(ids,labels))})
    with (ROOT/'diagnostics/source_trace.csv').open('w',encoding='utf-8',newline='') as f:
        cw=csv.writer(f);cw.writerow(['source_cell','source_header_cell','quarter','series_id','source_value','gold_cell'])
        for i,(q,c) in enumerate(zip(quarters,cols),3):
            for j,(id,v) in enumerate(zip(ids,data[i-3]),8):cw.writerow([f'{L(c)}{j}',f'{L(c)}7',q,id,v,f'{L(j-6)}{i}'])
    print('built',len(data)*len(ids),'source cells',len(cache),'formulas')
if __name__=='__main__':build()
