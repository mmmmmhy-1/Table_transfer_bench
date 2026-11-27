#!/usr/bin/env python3
"""Rebuild Gold from the original unchanged input. Keep semantic categories as explicit values."""
from __future__ import annotations
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import statistics
from evaluate import expected_from_input

DIR=Path(__file__).resolve().parent
NAVY='173B72';LIGHT='CFD9EB';WHITE='FFFFFF';GRID='5572B8';GRAY='536174'

def style(c,fill=WHITE,bold=False,fg=NAVY,align='left',size=11,border=True):
    c.font=Font(name='Aptos',bold=bold,color=fg,size=size)
    c.alignment=Alignment(vertical='center',horizontal=align,wrap_text=True)
    if fill:c.fill=PatternFill('solid',fgColor=fill)
    if border:
        sd=Side(style='thin',color=GRID)
        c.border=Border(left=sd,right=sd,top=sd,bottom=sd)

def build():
    rows,target=expected_from_input()
    met=sum(score>=target for _,score,_ in rows)
    wb=Workbook();w=wb.active;w.title='Performance';w.sheet_view.showGridLines=False;w.sheet_view.zoomScale=85
    for col,width in {'A':32,'B':15,'C':15,'D':15,'E':15,'F':15,'G':21}.items():w.column_dimensions[col].width=width
    for rg in ('A1:A4','B1:G1','D2:F2','B4:C4','D4:F4'):w.merge_cells(rg)
    for addr,v in {'A1':'Company','B1':'Performance','B2':'Actual','C2':'Target','D2':'Rank','G2':'Target Assessment','B3':'2025-26','C3':'2025-26','D3':'2024-25\nRank','E3':'2025-26\nRank','F3':'Change','G3':'2025-26','B4':'Score','D4':'C-MeX Rank','G4':'Status'}.items():w[addr]=v
    for r in range(1,5):
        w.row_dimensions[r].height=37 if r==3 else 24
        for row in w.iter_rows(min_row=r,max_row=r,min_col=1,max_col=7):
            for c in row:
                if c.__class__.__name__!='MergedCell':style(c,fill=LIGHT,bold=True,align='center' if c.column>1 else 'left')
    first=5;last=first+len(rows)-1
    caches={}
    for r,(name,score,prior) in enumerate(rows,first):
        rank=1+sum(v>score for _,v,_ in rows)
        status='Met' if score>=target else 'Below'
        vals=[name,score,target,prior,f'=RANK.EQ(B{r},$B${first}:$B${last},0)',f'=D{r}-E{r}',f'=IF(B{r}>=C{r},"Met","Below")']
        for j,v in enumerate(vals,1):
            c=w.cell(r,j,v);style(c,align='left' if j in (1,7) else 'center',fg='1A2438' if j in (1,7) else NAVY)
            if j in (2,3):c.number_format='0.00'
        caches[f'E{r}']=rank;caches[f'F{r}']=prior-rank;caches[f'G{r}']=status
        w.row_dimensions[r].height=23
    mr=last+1
    for j,v in enumerate(['Sector median',f'=MEDIAN(B{first}:B{last})',target,None,None,None,None],1):
        c=w.cell(mr,j,v);style(c,fill=LIGHT,bold=True,align='left' if j==1 else 'center')
        if j in (2,3):c.number_format='0.00'
    caches[f'B{mr}']=statistics.median(x[1] for x in rows)
    w.row_dimensions[mr].height=26
    sr=mr+3
    for j,v in enumerate(['Target attainment summary','Companies','Share of companies'],1):
        cell=w.cell(sr,j,v);style(cell,fill=LIGHT,bold=True)
    w.row_dimensions[sr].height=24
    countref=f'$G${first}:$G${last}';name_ref=f'$A${first}:$A${last}'
    for rr,label,k,expected_count in [(sr+1,'Met target','Met',met),(sr+2,'Below target','Below',len(rows)-met)]:
        vals=[label,f'=COUNTIF({countref},"{k}")',f'=B{rr}/COUNTA({name_ref})']
        for j,value in enumerate(vals,1):
            c=w.cell(rr,j,value);style(c,align='left' if j==1 else 'center')
            if j==3:c.number_format='0.00%'
        caches[f'B{rr}']=expected_count;caches[f'C{rr}']=expected_count/len(rows)
    note=sr+5
    w.merge_cells(start_row=note,start_column=1,end_row=note,end_column=7)
    w.cell(note,1,'Source: Ofwat WCOPR 2025-26; values derived from user-supplied report screenshot. Status: Actual >= Target.')
    style(w.cell(note,1),fill=None,fg=GRAY,border=False,size=9)
    w.row_dimensions[note].height=27
    w.freeze_panes='B5';wb.calculation.fullCalcOnLoad=True
    result=DIR/'gold_output.xlsx';wb.save(result)
    # Openpyxl leaves cached formula results empty; inject independently computed caches for offline viewing/evaluation.
    ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    temp=DIR/'gold_cached.tmp';seen=set()
    with ZipFile(result) as zin,ZipFile(temp,'w') as zout:
        for item in zin.infolist():
            payload=zin.read(item.filename)
            if item.filename=='xl/worksheets/sheet1.xml':
                root=ET.fromstring(payload)
                for cell in root.iter(ns+'c'):
                    addr=cell.get('r')
                    if addr not in caches:continue
                    assert cell.find(ns+'f') is not None,addr
                    val=caches[addr]
                    if isinstance(val,str):cell.set('t','str')
                    else:cell.set('t','n')
                    v=cell.find(ns+'v')
                    if v is None:v=ET.SubElement(cell,ns+'v')
                    v.text=str(val);seen.add(addr)
                payload=ET.tostring(root,encoding='utf-8',xml_declaration=True)
            zout.writestr(item,payload)
    assert seen==set(caches),seen.symmetric_difference(caches)
    temp.replace(result)
    return result
if __name__=='__main__':print(build())
