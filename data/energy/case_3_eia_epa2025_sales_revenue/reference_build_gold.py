"""Build the reference result from input.xlsx only; no published totals are used."""
from pathlib import Path
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET
import sys

SECTORS=['Residential','Commercial','Industrial','Transportation']
YEARS=[2025,2024]
GROUPS=['Sales of Electricity to Ultimate Customers (million kWh)','Revenue from Sales of Electricity to Ultimate Customers (million dollars)','Average Price of Electricity to Ultimate Customers (cents/kWh)']
ROOT='Total U.S. Electric Power Industry'
URL='https://www.eia.gov/electricity/annual/table.php?t=epa_01_01.html'

def read_inputs(path):
    w=load_workbook(path,data_only=True)
    out=[]
    for sheet in ['Sales','Revenue']:
        d={}
        for a,y,v in w[sheet].iter_rows(min_row=2,values_only=True):
            assert (a,y) not in d and type(v)==int and v>0
            d[a,y]=v
        assert set(d)=={(a,y) for a in SECTORS for y in YEARS}
        out.append(d)
    return out

def rnd(value,digits):
    return value.quantize(Decimal(10)**(-digits),rounding=ROUND_HALF_UP)

def build(src,dst):
    sales,rev=read_inputs(src)
    w=Workbook();s=w.active;s.title='Sales Revenue and Price'
    s.append(['Sales, Revenue and Average Electricity Price | 2025 and 2024'])
    s.append(['Sector',ROOT]);s.merge_cells('A1:J1');s.merge_cells('A2:A4');s.merge_cells('B2:J2')
    for c,group in zip([2,5,8],GROUPS):
        s.cell(3,c,group);s.merge_cells(start_row=3,start_column=c,end_row=3,end_column=c+2)
        for j,label in enumerate(['Year 2025','Year 2024','Percentage Change']):s.cell(4,c+j,label)
    for i,a in enumerate(SECTORS+['All Sectors'],5):
        s.cell(i,1,a)
        for col,y,values in [(2,2025,sales),(3,2024,sales),(5,2025,rev),(6,2024,rev)]:
            if a=='All Sectors':
                letter=get_column_letter(col);s.cell(i,col,f'=SUM({letter}5:{letter}8)')
            else:
                s.cell(i,col,values[a,y]);s.cell(i,col).comment=Comment('Displayed source value: '+URL,'Source')
        for col,formula in [(4,f'=ROUND(B{i}/C{i}-1,3)'),(7,f'=ROUND(E{i}/F{i}-1,3)'),(8,f'=ROUND(100*E{i}/B{i},2)'),(9,f'=ROUND(100*F{i}/C{i},2)'),(10,f'=ROUND((E{i}/B{i})/(F{i}/C{i})-1,3)')]:s.cell(i,col,formula)
    for r in range(1,10):
        s.row_dimensions[r].height=24 if r!=3 else 42
        for c in range(1,11):
            cell=s.cell(r,c);cell.alignment=Alignment(horizontal='left' if c==1 else 'center' if r<=4 else 'right',vertical='center',wrap_text=r<=4)
            if r<=4:
                cell.fill=PatternFill('solid',fgColor='214768' if r<=2 else 'DCE8F5');cell.font=Font(name='Calibri',bold=True,color='FFFFFF' if r<=2 else '214768',size=11)
            else:
                cell.font=Font(name='Calibri',bold=r==9,color='24374B' if cell.data_type=='f' or c==1 else '146B45',size=11)
                if r==9:cell.fill=PatternFill('solid',fgColor='DCE8F5');cell.border=Border(top=Side(style='thin',color='214768'))
                elif r%2==0:cell.fill=PatternFill('solid',fgColor='F4F7FA')
                if c in [2,3,5,6]:cell.number_format='#,##0'
                if c in [4,7,10]:cell.number_format='0.0%'
                if c in [8,9]:cell.number_format='0.00'
    s.column_dimensions['A'].width=23
    for c in range(2,11):s.column_dimensions[get_column_letter(c)].width=18 if c in [4,7,10] else 16
    s.freeze_panes='B5';s.sheet_view.showGridLines=False
    s['A1'].comment=Comment('Adapted from EIA Electric Power Annual, Table 1.1. All derived values recomputed from displayed sector-level inputs. '+URL,'Source')
    w.save(dst)
    # Recalculate the exact formulas with Decimal and inject numeric caches without changing layout.
    for y in YEARS:
        sales['All Sectors',y]=sum(sales[a,y] for a in SECTORS);rev['All Sectors',y]=sum(rev[a,y] for a in SECTORS)
    cache={}
    for r,a in enumerate(SECTORS+['All Sectors'],5):
        b,c=[sales[a,y] for y in YEARS];e,f=[rev[a,y] for y in YEARS]
        hp=Decimal(e)/Decimal(b)*100;ip=Decimal(f)/Decimal(c)*100
        cache.update({f'D{r}':rnd(Decimal(b)/c-1,3),f'G{r}':rnd(Decimal(e)/f-1,3),f'H{r}':rnd(hp,2),f'I{r}':rnd(ip,2),f'J{r}':rnd(hp/ip-1,3)})
        if r==9:cache.update({f'{k}{r}':v for k,v in zip('BCEF',[b,c,e,f])})
    ns={'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'};tmp=Path(str(dst)+'.tmp')
    with ZipFile(dst) as zin,ZipFile(tmp,'w',ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            raw=zin.read(info.filename)
            if info.filename=='xl/worksheets/sheet1.xml':
                tree=ET.fromstring(raw)
                for cell in tree.findall('.//x:c',ns):
                    if cell.attrib.get('r') in cache:
                        v=cell.find('x:v',ns)
                        if v is None:v=ET.SubElement(cell,'{'+ns['x']+'}v')
                        v.text=str(cache[cell.attrib['r']]);cell.attrib.pop('t',None)
                raw=ET.tostring(tree,encoding='utf-8',xml_declaration=True)
            zout.writestr(info,raw)
    tmp.replace(dst)
if __name__=='__main__':
    here=Path(__file__).parent
    build(Path(sys.argv[1]) if len(sys.argv)>1 else here/'input.xlsx',Path(sys.argv[2]) if len(sys.argv)>2 else here/'gold_output.xlsx')
