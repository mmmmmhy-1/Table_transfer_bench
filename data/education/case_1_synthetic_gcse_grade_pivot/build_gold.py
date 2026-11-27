#!/usr/bin/env python3
"""Deterministically build the self-contained GCSE Wales 2026 Task1 Gold from input.xlsx."""
from pathlib import Path
from openpyxl import Workbook,load_workbook
from collections import OrderedDict
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
NAVY='18324A';TEAL='197F86';PURPLE='7160A3';INK='233244'
def paint(cell,bg=None,color=INK,bold=False,size=10):
    cell.font=Font(name='Aptos',size=size,bold=bold,color=color)
    cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    if bg:cell.fill=PatternFill('solid',fgColor=bg)
def init(ws,last,subtitle):
    ws.sheet_view.showGridLines=False
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=last)
    a=ws.cell(1,1);a.value='SYNTHETIC GCSE  |  INDEPENDENT GRADE DISTRIBUTION';paint(a,NAVY,'FFFFFF',True,15)
    ws.row_dimensions[1].height=39
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=last)
    b=ws.cell(2,1);b.value=subtitle;paint(b,'E7EFF5',NAVY,False,10)
    ws.row_dimensions[2].height=27
    ws.row_dimensions[3].height=28;ws.row_dimensions[4].height=28;ws.row_dimensions[5].height=26
    for c in range(1,last+1):ws.column_dimensions[get_column_letter(c)].width=13
    ws.column_dimensions['A'].width=30;ws.column_dimensions['B'].width=17
    ws.freeze_panes='D6' if last==23 else 'C6';ws.sheet_view.zoomScale=80

def header(ws,dim_names):
    d=len(dim_names);final=d+20
    for col,name in enumerate(dim_names,1):
        ws.merge_cells(start_row=3,start_column=col,end_row=5,end_column=col)
        c=ws.cell(3,col);c.value=name;paint(c,NAVY,'FFFFFF',True)
    for yr,start in ((2025,d+1),(2026,d+11)):
        ws.merge_cells(start_row=3,start_column=start,end_row=3,end_column=start+9)
        c=ws.cell(3,start);c.value=str(yr);paint(c,TEAL if yr==2025 else PURPLE,'FFFFFF',True,12)
        ws.merge_cells(start_row=4,start_column=start,end_row=5,end_column=start)
        c=ws.cell(4,start);c.value='Number sat';paint(c,'DDEAEF',NAVY,True)
        ws.merge_cells(start_row=4,start_column=start+1,end_row=4,end_column=start+9)
        c=ws.cell(4,start+1);c.value='Independent grade share (%)';paint(c,'DAEEEE' if yr==2025 else 'EBE4F7',NAVY,True)
        for j,g in enumerate(['A*','A','B','C','D','E','F','G','U'],1):
            c=ws.cell(5,start+j);c.value=g;paint(c,'E9F6F4' if yr==2025 else 'F1EAF9',NAVY,True)
    return final

ROOT=Path(__file__).resolve().parent
src=load_workbook(ROOT/'input.xlsx',data_only=True)
ws=src['Table 3']
assert [ws.cell(1,c).value for c in range(1,17)]==['Category','Year','Subject','Location','Age','Sex','Number sat','A* %','A*-A %','A*-B %','A*-C %','A*-D %','A*-E %','A*-F %','A*-G %','A*-U %']
keyed={};subjects=[]
for row in ws.iter_rows(min_row=2,values_only=True):
    cat,year,subject,loc,age,sex,n,*cumulative=row
    assert cat=='GCSE' and loc=='Wales' and year in (2025,2026)
    key=(subject,age,sex,year);assert key not in keyed
    keyed[key]=[n]+[cumulative[0]]+[cumulative[i]-cumulative[i-1] for i in range(1,9)]
    if subject not in subjects:subjects.append(subject)
assert len(keyed)==372 and len(subjects)==31
out=Workbook();s=out.active;s.title='Independent Grades'
init(s,23,'2025 vs 2026  |  Subject > Age > Sex row hierarchy  |  independent grade percentages from cumulative grades')
header(s,['Subject','Age','Sex'])
r=6
for subj in subjects:
    subj_start=r
    for age in ['All ages','16']:
        age_start=r
        for sex in ('Female','Male','Male and Female'):
            s.cell(r,3,sex)
            for year,start in ((2025,4),(2026,14)):
                for j,v in enumerate(keyed[(subj,age,sex,year)]):
                    c=s.cell(r,start+j,v)
                    c.number_format='#,##0' if j==0 else '0.0000"%"'
            for col in range(3,24):paint(s.cell(r,col),'FFFFFF' if r%2==0 else 'F4F8FA')
            s.row_dimensions[r].height=23
            r+=1
        s.merge_cells(start_row=age_start,start_column=2,end_row=r-1,end_column=2)
        s.cell(age_start,2,age);paint(s.cell(age_start,2),'E8EFF5',NAVY,True)
    s.merge_cells(start_row=subj_start,start_column=1,end_row=r-1,end_column=1)
    s.cell(subj_start,1,subj);paint(s.cell(subj_start,1),'DFEBF0',NAVY,True)
assert r==192
s.print_area='A1:W191'
out.save(ROOT/'gold_output.xlsx')
print('Generated',ROOT/'gold_output.xlsx')
