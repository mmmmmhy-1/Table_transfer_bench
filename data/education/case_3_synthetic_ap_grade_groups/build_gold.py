#!/usr/bin/env python3
"""Rebuild AP grade-level semantic integration preview from the synthetic input workbook.

No model runs are conducted by this script. The input is generated with scripts/build_synthetic_education.mjs.
"""
from __future__ import annotations
from copy import copy
from decimal import Decimal, getcontext
from pathlib import Path
from collections import Counter
import re, json, csv, shutil, zipfile, tempfile, os
from xml.etree import ElementTree as ET
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.dimensions import ColumnDimension

getcontext().prec=42
ROOT=Path(__file__).resolve().parent
SOURCE=ROOT/'input.xlsx'
GOLD=ROOT/'gold_output.xlsx'
TRACE=ROOT/'source_trace.csv'

# Physical coordinates are reference-builder details only; never expose in Discovery prompt.
PANELS=[
  (5,'A','G','M','P'),   # 9th
  (5,'W','Y','AA','AB'),  # 10th
  (15,'A','H','N','Q'),  # 11th
  (15,'W','Y','AA','AB'), # 12th
  (25,'A','H','N','Q'),  # past high school
  (25,'W','Y','AA','AB'), # prior 9th
  (35,'B','I','O','R'),  # all students
]
HEADERS=['Student Group','Count 5','Count 4','Count 3','Count 2','Count 1',
         'Published Share 5','Published Share 4','Published Share 3','Published Share 2','Published Share 1',
         'Published Total Count','Published Share Sum','Published 3+ Rate','Published Mean',
         'Calculated 3+ Count','Calculated 3+ Rate','Rate Difference (pp)']


def dec(v):
    return Decimal(str(v))


def parse_share(cell):
    """Return a source percentage as a fraction, recognizing real Excel % format."""
    v=cell.value
    if v is None: raise ValueError('Blank percentage at '+cell.coordinate)
    if isinstance(v,bool): raise ValueError('Boolean percentage '+cell.coordinate)
    if isinstance(v,(int,float,Decimal)):
        n=dec(v)
        # Only Excel percent number_format means stored fraction.
        if '%' not in cell.number_format:
            n /= 100
    elif isinstance(v,str):
        raw=v.strip().replace(',','')
        n=dec(raw[:-1].strip())/100 if raw.endswith('%') else dec(raw)/100
    else: raise ValueError('Unrecognized percentage type at '+cell.coordinate)
    return n


def read_panels(path):
    wb=openpyxl.load_workbook(path,read_only=False,data_only=True)
    ws=wb.active
    records=[];trace=[]
    for idx,(r,group_col,count_col,share_col,extra_col) in enumerate(PANELS):
        label=ws[f'{group_col}{r}'].value
        if not isinstance(label,str) or not label.strip():raise AssertionError('Missing label on panel '+str(idx))
        counts=[];shares=[]
        for off,score in enumerate([5,4,3,2,1],start=2):
            score_cell=ws[f'{group_col}{r+off}']
            if str(score_cell.value).strip()!=str(score):raise AssertionError('Grade out of order: '+score_cell.coordinate)
            nc=ws[f'{count_col}{r+off}'];pc=ws[f'{share_col}{r+off}']
            if isinstance(nc.value,bool) or not isinstance(nc.value,int) or nc.value<0:raise ValueError('Invalid number in '+nc.coordinate)
            counts.append(nc.value);shares.append(parse_share(pc))
            trace.extend([
              dict(group=label,field=f'Count {score}',source_cell=nc.coordinate,raw_value=nc.value,number_format=nc.number_format,normalized_value=str(nc.value)),
              dict(group=label,field=f'Published Share {score}',source_cell=pc.coordinate,raw_value=str(pc.value),number_format=pc.number_format,normalized_value=str(shares[-1])),
            ])
        total_cell=ws[f'{count_col}{r+7}']; share_sum_cell=ws[f'{share_col}{r+7}']
        rate_cell=ws[f'{extra_col}{r+4}'];mean_cell=ws[f'{extra_col}{r+7}']
        total=int(total_cell.value)
        if sum(counts)!=total:raise AssertionError('Count totals mismatch '+str(label))
        pubsum=parse_share(share_sum_cell);pubrate=parse_share(rate_cell)
        mean_str=str(mean_cell.value).strip()
        match=re.fullmatch(r'\(\s*Mean\s+([0-9]+(?:\.[0-9]+)?)\s*\)',mean_str,re.IGNORECASE)
        if not match:raise ValueError('Malformed mean cell '+mean_cell.coordinate+' '+repr(mean_str))
        mean=dec(match.group(1))
        if not Decimal('0')<=pubrate<=Decimal('1.01'):raise ValueError('Invalid 3+ share')
        for name,cell,num in [
            ('Published Total Count',total_cell,total),('Published Share Sum',share_sum_cell,pubsum),
            ('Published 3+ Rate',rate_cell,pubrate),('Published Mean',mean_cell,mean)]:
            trace.append(dict(group=label,field=name,source_cell=cell.coordinate,raw_value=str(cell.value),number_format=cell.number_format,normalized_value=str(num)))
        count3=sum(counts[:3]);rate3=Decimal(count3)/Decimal(total) if total else None
        diff=(pubrate-rate3)*100 if rate3 is not None else None
        records.append(dict(label=label,counts=counts,shares=shares,total=total,share_sum=pubsum,
                            pubrate=pubrate,mean=mean,calc_count=count3,calc_rate=rate3,delta_pp=diff))
    expected_labels=[
    '9th Grade Students','10th Grade Students','11th Grade Students','12th Grade Students',
    'Students no longer in High School','Students not yet in 9th Grade','Total Scores - All Students']
    if [p['label'] for p in records]!=expected_labels:raise AssertionError('Unexpected group labels')
    for i in range(5):
        if sum(records[k]['counts'][i] for k in range(6))!=records[6]['counts'][i]:
            raise AssertionError('All Students score '+str(5-i)+' does not match component count')
    return records,trace


def inject_cached_results(path:Path,caches:dict):
    """OpenPyXL has no cached value writer. Store deterministic reference calculation result in XML <v>.

    Formulas remain present and recalculable by Excel. This is *not* an Agent evaluation method.
    """
    ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with zipfile.ZipFile(path,'r') as zin:
        contents={it.filename:(it,zin.read(it.filename)) for it in zin.infolist()}
    if 'xl/worksheets/sheet1.xml' not in contents:raise RuntimeError('No first worksheet')
    zinfo,raw=contents['xl/worksheets/sheet1.xml']
    root=ET.fromstring(raw)
    changed=set()
    for c in root.findall('.//m:sheetData/m:row/m:c',ns):
        addr=c.attrib.get('r')
        if addr not in caches:continue
        f=c.find('m:f',ns)
        if f is None:raise AssertionError('Expected formula cell for cached '+addr)
        v=c.find('m:v',ns)
        if v is None:v=ET.SubElement(c,'{'+ns['m']+'}v')
        v.text=str(caches[addr])
        changed.add(addr)
    if changed!=set(caches):raise AssertionError('Missing formula caches '+str(set(caches)-changed))
    ET.register_namespace('',ns['m'])
    newraw=ET.tostring(root,encoding='utf-8',xml_declaration=False)
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',dir=path.parent);os.close(fd)
    try:
        with zipfile.ZipFile(tmp,'w') as zout:
            for name,(item,data) in contents.items():
                zout.writestr(item,newraw if name=='xl/worksheets/sheet1.xml' else data)
        os.replace(tmp,path)
    finally:
        if os.path.exists(tmp):os.remove(tmp)


def make_gold(records):
    wb=openpyxl.Workbook();ws=wb.active;ws.title='AP Grade Comparison'
    ws.sheet_view.showGridLines=False
    dark='19324F';accent='1D7891';purple='754E93';green='167D6D';blue='2563A6';slate='5B6775'
    ws.merge_cells('A1:R1');ws['A1']='AP SCORE DISTRIBUTIONS  |  GRADE-LEVEL COMPARISON';ws['A1'].font=Font(name='Aptos Display',size=18,bold=True,color='FFFFFF');ws['A1'].fill=PatternFill('solid',fgColor=dark);ws['A1'].alignment=Alignment(vertical='center');ws.row_dimensions[1].height=35
    ws.merge_cells('A2:R2');ws['A2']='2025  •  Published values preserved  •  Recalculated 3+ outcomes highlighted  •  Percentages stored as numeric fractions';ws['A2'].font=Font(name='Aptos',italic=True,size=10,color='45566B');ws.row_dimensions[2].height=23
    ws.row_dimensions[3].height=10
    colors=[]
    for col,h in enumerate(HEADERS,1):
        cell=ws.cell(4,col,h)
        colcolor=dark if col==1 else (blue if 2<=col<=6 else (purple if 7<=col<=11 else (slate if 12<=col<=15 else green)))
        colors.append(colcolor)
        cell.fill=PatternFill('solid',fgColor=colcolor)
        cell.font=Font(name='Aptos',bold=True,size=10,color='FFFFFF')
        cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        cell.border=Border(bottom=Side(style='medium',color='FFFFFF'))
    ws.row_dimensions[4].height=43
    caches={}
    for i,rec in enumerate(records,start=5):
        vals=[rec['label']]+rec['counts']+[float(v) for v in rec['shares']]+[
           rec['total'],float(rec['share_sum']),float(rec['pubrate']),float(rec['mean']),
           f'=SUM(B{i}:D{i})', f'=IF(L{i}=0,"",P{i}/L{i})', f'=IF(L{i}=0,"",(N{i}-Q{i})*100)'
        ]
        if len(vals)!=18:raise AssertionError(len(vals))
        for col,val in enumerate(vals,start=1):
            c=ws.cell(i,col,val)
            c.font=Font(name='Aptos',size=10,color=('174F43' if col>=16 else ('0F385C' if col<12 and col>1 else '273548')),bold=(col==1 or col>=16))
            c.alignment=Alignment(vertical='center',horizontal='left' if col==1 else 'right',indent=1 if col==1 else 0)
            if i%2==0:c.fill=PatternFill('solid',fgColor='F3F7FA')
            if col>=16:c.fill=PatternFill('solid',fgColor='E5F3EF' if i%2 else 'DDF0E9')
            if col in list(range(2,7))+[12,16]:c.number_format='#,##0'
            if col in list(range(7,12))+[13,14,17]:c.number_format='0.00%'
            if col==15:c.number_format='0.00'
            if col==18:c.number_format='+0.0000;-0.0000;0.0000'
            if col in (1,6,11,15,18):c.border=Border(right=Side(style='thin',color='C9D6DE'))
        caches[f'P{i}']=str(rec['calc_count'])
        caches[f'Q{i}']=str(rec['calc_rate'])
        caches[f'R{i}']=str(rec['delta_pp'])
        ws.row_dimensions[i].height=30
    ws.merge_cells('A13:R13')
    ws['A13']='RECONCILIATION NOTE  •  Published 3+ rates reflect reported rounded score shares. Calculated 3+ rates use exact counts / published total count.'
    ws['A13'].font=Font(name='Aptos',size=10,color='37495C');ws['A13'].alignment=Alignment(wrap_text=True,vertical='center');ws['A13'].fill=PatternFill('solid',fgColor='E6EEF4');ws.row_dimensions[13].height=30
    ws.merge_cells('A14:R14')
    ws['A14']='Rate Difference (pp) = (Published 3+ Rate − Calculated 3+ Rate) × 100. Differences do not imply data errors.'
    ws['A14'].font=Font(name='Aptos',size=10,italic=True,color='37495C');ws.row_dimensions[14].height=25
    ws.merge_cells('A15:R15')
    ws['A15']='Source: independently generated AP-style practice data.'
    ws['A15'].font=Font(name='Aptos',size=9,italic=True,color='64748B')
    ws.row_dimensions[15].height=22
    ws.freeze_panes='B5'
    # Wide Excel: avoid auto-filter across deliberately styled grouped headers; data rows are 7.
    widths={'A':40, 'B':14, 'C':14,'D':14,'E':14,'F':14,
            'G':17,'H':17,'I':17,'J':17,'K':17,'L':19,'M':18,'N':19,'O':17,'P':19,'Q':20,'R':20}
    for k,v in widths.items():ws.column_dimensions[k].width=v
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.orientation='landscape';ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=1
    ws.print_options.horizontalCentered=True;ws.print_area='A1:R15';ws.sheet_properties.outlinePr.summaryBelow=True
    ws['N4'].comment=Comment('Preserve the reported percentage, not a recalculation from raw counts. Excel stores it as a fraction, e.g. 65.91% = 0.6591.','Benchmark')
    ws['M4'].comment=Comment('Preserve the published sum of displayed per-score shares, even when it is 99.99% or 100.01%.','Benchmark')
    ws['R4'].comment=Comment('Positive means published 3+ rate exceeds the rate computed from raw counts; unit is percentage points.','Benchmark')
    wb.calculation=openpyxl.workbook.properties.CalcProperties(calcMode='auto',fullCalcOnLoad=True)
    wb.save(GOLD)
    inject_cached_results(GOLD,caches)
    chk=openpyxl.load_workbook(GOLD,data_only=True); sheet=chk.active
    for cell,expected in caches.items():
        actual=sheet[cell].value
        if actual is None or abs(Decimal(str(actual))-Decimal(str(expected)))>Decimal('1e-12'):
            raise AssertionError('Formula cache invalid '+cell+' '+repr(actual))
    return caches


def main():
    if not SOURCE.is_file():raise FileNotFoundError(SOURCE)
    records,trace=read_panels(SOURCE)
    caches=make_gold(records)
    with TRACE.open('w',newline='',encoding='utf-8-sig') as f:
        wr=csv.DictWriter(f,fieldnames=['group','field','source_cell','raw_value','number_format','normalized_value']);wr.writeheader();wr.writerows(trace)
    print('PASS records:',len(records),'source fields traced:',len(trace),'cached formulas:',len(caches))
    for r in records:
        print(r['label'],r['total'],'published 3+ rate',r['pubrate'],'calculated',r['calc_rate'],'diff pp',r['delta_pp'])
    return records

if __name__=='__main__':main()
