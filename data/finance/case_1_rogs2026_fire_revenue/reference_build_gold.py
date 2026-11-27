#!/usr/bin/env python3
"""Deterministically construct a V2.2 OP1+OP2+OP7 preview case from RoGS 2026 Table 9A.1."""
import csv, hashlib, json, math, re, shutil, textwrap, zipfile
from collections import Counter
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

SOURCE = Path(__file__).resolve().parent/'input.xlsx'
ORIGINAL_SOURCE_NAME = 'rogs-2026-partd-section9-emergency-services-data-tables_0.xlsx'
ROOT = Path(__file__).resolve().parents[3]
CASE = ROOT/'data'/'finance'/'case_1_rogs2026_fire_revenue'
DIAG = CASE/'diagnostics'
CASE.mkdir(parents=True, exist_ok=True)
DIAG.mkdir(exist_ok=True)
if SOURCE.resolve()!=(CASE/'input.xlsx').resolve():
    shutil.copy2(SOURCE, CASE/'input.xlsx')
SRC_SHA = hashlib.sha256(SOURCE.read_bytes()).hexdigest()
SRC_URL = 'https://www.pc.gov.au/ongoing/report-on-government-services/emergency-management/emergency-services/'

SRC = load_workbook(SOURCE,data_only=True)
ws=SRC.active
assert ws.max_row == 232, (ws.max_row,ws.max_column)
YEAR_RE=re.compile(r'20\d{2}-\d{2}')
yrs=[(r,str(ws.cell(r,1).value)) for r in range(1,ws.max_row+1) if isinstance(ws.cell(r,1).value,str) and YEAR_RE.fullmatch(ws.cell(r,1).value)]
assert len(yrs)==10
cols=list(range(13,22))
JURS=['NSW','Vic','Qld','WA','SA','Tas','ACT','NT','Aust']
assert all(str(ws.cell(2,c).value).split()[0].strip()==label for c,label in zip(cols,JURS))

# The 18 source-row positions are verified against *every* annual block below.
FIELDS=[
  ('gov_australian','Government grants ($m)','Australian','Australian',2,'$m'),
  ('gov_state','Government grants ($m)','State and territory','State and territory',3,'$m'),
  ('gov_local','Government grants ($m)','Local','Local',4,'$m'),
  ('gov_total','Government grants ($m)','Total government grants','Total government grants',5,'$m'),
  ('levies_insurance','Levies ($m)','On insurance companies','On insurance companies',7,'$m'),
  ('levies_property','Levies ($m)','On property owners','On property owners',8,'$m'),
  ('levies_total','Levies ($m)','Total levies','Total levies',9,'$m'),
  ('other_user','Other sources ($m)','User charges','User charges',10,'$m'),
  ('other_misc','Other sources ($m)','Miscellaneous revenue','Miscellaneous revenue',11,'$m'),
  ('other_indirect','Other sources ($m)','Indirect government funding','Indirect government funding',12,'$m'),
  ('total_revenue','Overall total ($m)','Total revenue','Total revenue',13,'$m'),
  ('per_person','Per person ($)','Revenue per person','Revenue per person',14,'$'),
  ('pct_grants','Revenue composition (percentage points)','Government grants','Government grants',16,'%'),
  ('pct_levies','Revenue composition (percentage points)','Levies','Levies',17,'%'),
  ('pct_user','Revenue composition (percentage points)','User charges','User charges',18,'%'),
  ('pct_misc','Revenue composition (percentage points)','Miscellaneous revenue','Miscellaneous revenue',19,'%'),
  ('pct_indirect','Revenue composition (percentage points)','Indirect government funds','Indirect government funds',20,'%'),
  ('pct_total','Revenue composition (percentage points)','Total','Total',21,'%'),
]
assert len(FIELDS)==18
yearblocks={}
for r,y in yrs:
    assert y not in yearblocks
    for id,group,label,source_label,offset,unit in FIELDS:
        rr=r+offset
        actual=ws.cell(rr,3).value or ws.cell(rr,2).value
        assert actual==source_label,(y,id,actual,source_label)
        assert ws.cell(rr,12).value==unit,(y,id,rr,ws.cell(rr,12).value,unit)
    yearblocks[y]=r
assert list(yearblocks)==sorted(yearblocks,reverse=True)

def norm(v):
    if v=='..':return '..'
    if v is None:raise ValueError('Unexpected blank fact')
    assert isinstance(v,(int,float)) and not isinstance(v,bool),repr(v)
    return v

# Assemble the complete canonical fact panel without recomputing source-published statistics.
rows=[]; source_traces=[]
for year in sorted(yearblocks):
    start=yearblocks[year]
    for col,juris in zip(cols,JURS):
        values={}
        for idx,(id,group,label,source_label,offset,unit) in enumerate(FIELDS):
            cell=ws.cell(start+offset,col)
            v=norm(cell.value)
            values[id]=v
            source_traces.append(dict(year=year,jurisdiction=juris,metric_id=id,metric_group=group,source_metric=source_label,unit=unit,source_cell=cell.coordinate,value=v,kind='not_applicable' if v=='..' else 'numeric'))
        rows.append({'year':year,'jurisdiction':juris,'values':values})
assert len(rows)==90
assert len(source_traces)==1620
assert sum(x['kind']=='not_applicable' for x in source_traces)==50
assert len({(x['year'],x['jurisdiction'],x['metric_id']) for x in source_traces})==len(source_traces)
bykey={(x['year'],x['jurisdiction']):x for x in rows}
for x in rows:
    prior=str(int(x['year'][:4])-1)+'-'+str((int(x['year'][:4]))%100).zfill(2)
    old=bykey.get((prior,x['jurisdiction']))
    curr=x['values']['total_revenue']
    prev=old['values']['total_revenue'] if old is not None else None
    if isinstance(curr,(int,float)) and isinstance(prev,(int,float)) and prev!=0:
        x['yoy']=float(Decimal(str(curr))/Decimal(str(prev))-Decimal(1))
    else:x['yoy']=None
assert sum(x['yoy'] is not None for x in rows)==81
assert rows[-1]['year']=='2024-25' and rows[-1]['jurisdiction']=='Aust'

# Preserved original source notes and unit legend.
NOTES=[]
for rr in [224,226,227,228,229,230,232]:
    code=ws.cell(rr,1).value
    body=ws.cell(rr,3).value
    if rr==232:body=ws.cell(rr,5).value
    assert isinstance(body,str) and body.strip(),(rr,body)
    NOTES.append({'source_row':rr,'marker':code or ('Units' if rr==224 else 'Source'), 'text':body})

# Workbooks.
navy='163A64'; bright='1D557E'; bluish='DCEAF7'; teal='E0F2F0'; white='FFFFFF'; pale='F1F6FB'; amber='FFF1D6'
thin=Side(style='hair',color='D2DEE9')

def style_main(cell, fill, text_color=navy,size=10,bold=True,wrap=True):
    cell.fill=PatternFill('solid',fgColor=fill)
    cell.font=Font(name='Aptos',size=size,bold=bold,color=text_color)
    cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=wrap)
    cell.border=Border(bottom=Side(style='thin',color='94AFCA'),right=thin)

def build_panel(target, with_group_headers=True, with_yoy=True, with_notes=True):
    book=Workbook(); sheet=book.active;sheet.title='Revenue Panel'
    sheet.sheet_view.showGridLines=False
    sheet.merge_cells(start_row=1,start_column=1,end_row=1,end_column=21 if with_yoy else 20)
    sheet['A1']="Fire service organisations | Annual revenue, 2015-16 to 2024-25 (2024-25 dollars)"
    style_main(sheet['A1'],navy,white,16)
    sheet.row_dimensions[1].height=35
    ncol=21 if with_yoy else 20
    sheet.merge_cells(start_row=2,start_column=1,end_row=2,end_column=ncol)
    sheet['A2']='RoGS 2026, Table 9A.1  ·  Jurisdiction includes published Aust aggregate  ·  Source percentage shares use percentage-point values'
    sheet['A2'].font=Font(name='Aptos',size=10,italic=True,color=bright)
    sheet['A2'].alignment=Alignment(vertical='center',wrap_text=True)
    sheet.row_dimensions[2].height=24
    if with_group_headers:
        merges=['A3:A4','B3:B4','C3:F3','G3:I3','J3:L3','M3:M4','N3:N4','O3:T3']+(['U3:U4'] if with_yoy else [])
        for rng in merges:sheet.merge_cells(rng)
        groups={1:'Financial Year',2:'Jurisdiction',3:'Government grants ($m)',7:'Levies ($m)',10:'Other sources ($m)',13:'Total revenue ($m)',14:'Revenue per person ($)',15:'Revenue composition (% points)'}
        if with_yoy:groups[21]='Total revenue YoY (%)'
        for col,text in groups.items():sheet.cell(3,col,text)
        for c,field in enumerate(FIELDS,start=3):
            if c not in (13,14):sheet.cell(4,c,field[2])
        for row_num in (3,4):
            for col in range(1,ncol+1):
                cell=sheet.cell(row_num,col)
                if cell.__class__.__name__=='MergedCell':continue
                style_main(cell,bright if row_num==3 else bluish,white if row_num==3 else navy,10 if row_num==3 else 9)
        sheet.row_dimensions[3].height=39;sheet.row_dimensions[4].height=51
    else:
        headers=['Financial Year','Jurisdiction']+[f'{f[1]} | {f[2]}' for f in FIELDS]+(['Total revenue YoY (%)'] if with_yoy else [])
        for c,h in enumerate(headers,start=1):
            sheet.cell(4,c,h);style_main(sheet.cell(4,c),bright,white,9)
        sheet.row_dimensions[4].height=60
    data_start=5
    cached={}
    for i,record in enumerate(rows):
        rr=data_start+i
        values=[record['year'],record['jurisdiction']]+[record['values'][f[0]] for f in FIELDS]
        for col,value in enumerate(values,start=1):
            cell=sheet.cell(rr,col,value)
            if i//9%2 == 0:cell.fill=PatternFill('solid',fgColor=white)
            else:cell.fill=PatternFill('solid',fgColor=pale)
            cell.font=Font(name='Aptos',size=10,color=('136F63' if col>2 else navy),bold=(col<=2 or col==13))
            cell.alignment=Alignment(vertical='center',horizontal='left' if col<=2 else 'right')
            cell.border=Border(bottom=thin)
            if col in range(15,21):cell.number_format='0.0"%";[Red](0.0"%");0.0"%"'
            elif col==14:cell.number_format='#,##0.00;[Red](#,##0.00);0.00'
            elif col>=3:cell.number_format='#,##0.0;[Red](#,##0.0);0.0'
            if value=='..':
                cell.font=Font(name='Aptos',size=10,color='A05A15',italic=True)
                cell.fill=PatternFill('solid',fgColor=amber)
        if with_yoy:
            cell=sheet.cell(rr,21)
            if i>=9:
                prior_row=rr-9
                cell.value=f'=IFERROR(M{rr}/M{prior_row}-1,"")'
                cached[rr]=record['yoy']
            else:cell.value=None
            cell.number_format='0.00%;[Red](0.00%);0.00%'
            cell.fill=PatternFill('solid',fgColor='E5F3F3' if i//9%2==0 else 'D4E9E9')
            cell.font=Font(name='Aptos',size=10,color='0F5750',bold=True)
            cell.alignment=Alignment(horizontal='right',vertical='center')
            cell.border=Border(bottom=thin)
        if i%9==0:
            for c in range(1,ncol+1):
                cc=sheet.cell(rr,c)
                cc.border=Border(top=Side(style='medium',color='5A86B2'),bottom=thin)
        sheet.row_dimensions[rr].height=19
    sheet.freeze_panes='C5'
    sheet.auto_filter.ref=f'A4:{get_column_letter(ncol)}94'
    sheet.print_title_rows='1:4'
    sheet.sheet_properties.pageSetUpPr.fitToPage=True
    sheet.page_setup.orientation='landscape'
    sheet.page_setup.fitToWidth=1
    sheet.page_setup.fitToHeight=0
    sheet.sheet_properties.outlinePr.summaryBelow=True
    sheet.column_dimensions['A'].width=16
    sheet.column_dimensions['B'].width=16
    for c in range(3,ncol+1):sheet.column_dimensions[get_column_letter(c)].width=15
    for c in (4,6,10,12,13,14):sheet.column_dimensions[get_column_letter(c)].width=19
    for c in (8,9):sheet.column_dimensions[get_column_letter(c)].width=17
    if with_yoy:sheet.column_dimensions['U'].width=19
    # Explanation not in scored data table; Notes sheet preserves the original text verbatim.
    if with_notes:
        notes=book.create_sheet('Source Notes')
        notes.sheet_view.showGridLines=False
        notes.merge_cells('A1:C1');notes['A1']='Table 9A.1 | Source notes & original data caveats';style_main(notes['A1'],navy,white,15)
        notes.row_dimensions[1].height=34
        notes['A3']='Public source';notes['B3']=SRC_URL
        notes['A4']='Original workbook';notes['B4']=ORIGINAL_SOURCE_NAME
        notes['A5']='Original table';notes['B5']='Table 9A.1: Major sources of fire service organisations revenue'
        notes['A6']='Year basis';notes['B6']='Financial year ending in June; source is reported in 2024-25 dollars'
        for r,nt in enumerate(NOTES,start=8):
            notes.cell(r,1,str(nt['marker']))
            notes.cell(r,2,nt['text'])
            notes.cell(r,3,f'Source row {nt["source_row"]}')
            notes.cell(r,2).alignment=Alignment(wrap_text=True,vertical='top')
            notes.row_dimensions[r].height=38 if len(nt['text'])<150 else 76
        for row in notes:
            for c in row:
                if c.value is not None and c.coordinate!='A1':
                    c.font=Font(name='Aptos',size=10,color='173A5E',bold=(c.column==1))
        notes.column_dimensions['A'].width=23
        notes.column_dimensions['B'].width=120
        notes.column_dimensions['C'].width=17
        notes.freeze_panes='B8'
        notes['B3'].hyperlink=SRC_URL
        notes['B3'].font=Font(name='Aptos',size=10,color='0563C1',underline='single')
    book.calculation.fullCalcOnLoad=True
    book.calculation.forceFullCalc=True
    book.save(target)
    if cached:patch_formula_cache(target,cached)
    return len(sheet.merged_cells.ranges) - 2

def patch_formula_cache(filepath,caches):
    """Store verifiably computed numeric formula caches in worksheet XML, without altering formulas or styles."""
    ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    tmp=filepath.with_suffix('.temp.xlsx')
    patched=0
    with zipfile.ZipFile(filepath,'r') as fin,zipfile.ZipFile(tmp,'w') as fout:
        for item in fin.infolist():
            data=fin.read(item.filename)
            if item.filename=='xl/worksheets/sheet1.xml':
                root=ET.fromstring(data)
                for c in root.iter(ns+'c'):
                    ref=c.get('r','')
                    if ref.startswith('U') and ref[1:].isdigit() and int(ref[1:]) in caches:
                        v=c.find(ns+'v')
                        assert c.find(ns+'f') is not None,ref
                        if v is None:v=ET.SubElement(c,ns+'v')
                        v.text=repr(caches[int(ref[1:])])
                        c.set('t','n')
                        patched+=1
                data=ET.tostring(root,encoding='utf-8')
            fout.writestr(item,data)
    assert patched==len(caches),(patched,len(caches))
    tmp.replace(filepath)

GOLD=CASE/'gold_output.xlsx'
MERGES=build_panel(GOLD,True,True,True)
INTERMEDIATE=DIAG/'intermediate_reshape_panel.xlsx'
build_panel(INTERMEDIATE,False,False,False)
# The standalone preview file is not generated by this reproducibility script.

# Cross-check formula/cache equality and all raw facts.
withvalues=load_workbook(GOLD,data_only=True)
withformulas=load_workbook(GOLD,data_only=False)
sheet=withvalues['Revenue Panel'];form=withformulas['Revenue Panel']
assert sheet.max_column==21 and sheet.max_row==94
assert len(form.merged_cells.ranges)==MERGES+2
for idx,record in enumerate(rows):
    r=idx+5
    assert sheet.cell(r,1).value==record['year'] and sheet.cell(r,2).value==record['jurisdiction']
    for c,f in enumerate(FIELDS,start=3):
        assert sheet.cell(r,c).value==record['values'][f[0]],(r,c,sheet.cell(r,c).value,record['values'][f[0]])
    if record['yoy'] is None:assert sheet.cell(r,21).value is None
    else:
        assert form.cell(r,21).data_type=='f'
        assert math.isclose(sheet.cell(r,21).value,record['yoy'],rel_tol=1e-12,abs_tol=1e-12)
assert len(withvalues.sheetnames)==2

with (DIAG/'source_trace.csv').open('w',newline='',encoding='utf-8-sig') as f:
    writer=csv.DictWriter(f,fieldnames=list(source_traces[0]))
    writer.writeheader();writer.writerows(source_traces)
canon={
  'version':'2.2','case_id':'TTB_V2_2_ROGS_2026_9A1_OP1_OP2_OP7_001',
  'year_order':sorted(yearblocks),'jurisdiction_order':JURS,
  'metric_definitions':[{'id':i,'parent_group':g,'display_name':l,'source_label':src,'source_row_offset':off,'unit':unit} for i,g,l,src,off,unit in FIELDS],
  'value_policy':'source values preserved as numeric / .. not applicable; original percent shares are percentage points',
  'derived_policy':'same-jurisdiction YoY of the published total revenue in $m, unrounded internal value; initial fiscal year blank',
  'records':rows,
  'original_notes':NOTES,
  'source_sha256':SRC_SHA,
}
(CASE/'gold_canonical.json').write_text(json.dumps(canon,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')

# Metric IDs and multi-level header group are explicitly stated; no output values, counts or reference code leaked.
(CASE/'instruction.txt').write_text('''Transform the attached RoGS 2026 Table 9A.1 Excel workbook into a chronological jurisdiction-level annual revenue comparison workbook named submission.xlsx. The input has repeated financial-year sections and jurisdiction columns. Do not use any external data.\n\nCreate a worksheet named "Revenue Panel" with one record per existing financial year and source jurisdiction. Sort fiscal years from earliest to latest, and within each year preserve the left-to-right source jurisdiction order (including the published "Aust" aggregate, which must not be recomputed). The first two fields must be "Financial Year" and "Jurisdiction". Each year-jurisdiction record must contain all the following eighteen distinct published measures, in the indicated group and field order:\n\nGovernment grants ($m): Australian; State and territory; Local; Total government grants.\nLevies ($m): On insurance companies; On property owners; Total levies.\nOther sources ($m): User charges; Miscellaneous revenue; Indirect government funding.\nOverall total ($m): Total revenue.\nPer person ($): Revenue per person.\nRevenue composition (percentage points): Government grants; Levies; User charges; Miscellaneous revenue; Indirect government funds; Total.\n\nRepresent the hierarchical measure groups as a genuine two-row column header with appropriate parent headers and merged Excel cells. Use single identity columns for Financial Year and Jurisdiction. Do not add fictional subgroup hierarchy, and keep the overall Total revenue measure distinct from other revenue sources. Keep the original numerical facts, including source-published subtotals and the "Aust" aggregate, exactly as given; do not recompute any original measure from components. Keep the original missing-value marker ".." as text meaning Not applicable, distinct from numeric zero. Preserve all units: monetary-revenue fields are in millions of dollars, revenue per person is dollars, and the six published revenue-composition values are numeric *percentage points* (for instance 48.5 means 48.5%, not 0.485). Display those source percentages with a percent symbol without scaling their stored values.\n\nAppend one new column "Total revenue YoY (%)": for each jurisdiction and fiscal year after its earliest available year, calculate (current-year published Total revenue / previous-year published Total revenue) - 1. The comparison must use the immediately preceding financial year for the same jurisdiction. Store a numeric fractional growth rate (such as 0.05 for 5%) and display it to two decimal places as a percentage; do not round the underlying numeric calculation. Leave YoY blank if the prior year is unavailable, missing, or zero. Do not generate new summary rows.\n\nPreserve source units, notation, interpretation cautions, provenance and footnotes in a separate worksheet named "Source Notes". Exclude pure styling attributes (fill color/font) from factual correctness. Keep the final result as a valid .xlsx workbook named submission.xlsx.\n''',encoding='utf-8')
(CASE/'instruction_guided.txt').write_text('''Transform the attached RoGS 2026 Table 9A.1 Excel workbook into a chronological jurisdiction-level annual revenue comparison workbook named submission.xlsx. The input has repeated financial-year sections and jurisdiction columns. Do not use any external data.\n\n[INPUT-STRUCTURE LOCATOR ONLY] The source data is on Sheet1. The fiscal-year labels identify repeated year blocks in column A. Within each year block, revenue group headings are in column B, and specific submeasures are in column C. The unit labels are in column L, and the jurisdictions are the nine consecutive data columns to the right. Each year block repeats the same relative metric order; the footnotes and source are below the year blocks.\n\nCreate a worksheet named "Revenue Panel" with one record per existing financial year and source jurisdiction. Sort fiscal years from earliest to latest, and within each year preserve the left-to-right source jurisdiction order (including the published "Aust" aggregate, which must not be recomputed). The first two fields must be "Financial Year" and "Jurisdiction". Each year-jurisdiction record must contain all the following eighteen distinct published measures, in the indicated group and field order:\n\nGovernment grants ($m): Australian; State and territory; Local; Total government grants.\nLevies ($m): On insurance companies; On property owners; Total levies.\nOther sources ($m): User charges; Miscellaneous revenue; Indirect government funding.\nOverall total ($m): Total revenue.\nPer person ($): Revenue per person.\nRevenue composition (percentage points): Government grants; Levies; User charges; Miscellaneous revenue; Indirect government funds; Total.\n\nRepresent the hierarchical measure groups as a genuine two-row column header with appropriate parent headers and merged Excel cells. Use single identity columns for Financial Year and Jurisdiction. Do not add fictional subgroup hierarchy, and keep the overall Total revenue measure distinct from other revenue sources. Keep the original numerical facts, including source-published subtotals and the "Aust" aggregate, exactly as given; do not recompute any original measure from components. Keep the original missing-value marker ".." as text meaning Not applicable, distinct from numeric zero. Preserve all units: monetary-revenue fields are in millions of dollars, revenue per person is dollars, and the six published revenue-composition values are numeric *percentage points* (for instance 48.5 means 48.5%, not 0.485). Display those source percentages with a percent symbol without scaling their stored values.\n\nAppend one new column "Total revenue YoY (%)": for each jurisdiction and fiscal year after its earliest available year, calculate (current-year published Total revenue / previous-year published Total revenue) - 1. The comparison must use the immediately preceding financial year for the same jurisdiction. Store a numeric fractional growth rate (such as 0.05 for 5%) and display it to two decimal places as a percentage; do not round the underlying numeric calculation. Leave YoY blank if the prior year is unavailable, missing, or zero. Do not generate new summary rows.\n\nPreserve source units, notation, interpretation cautions, provenance and footnotes in a separate worksheet named "Source Notes". Exclude pure styling attributes (fill color/font) from factual correctness. Keep the final result as a valid .xlsx workbook named submission.xlsx.\n''',encoding='utf-8')

M={
  'benchmark':'Table Transformation Benchmark','benchmark_version':'2.2',
  'case_id':'TTB_V2_2_ROGS_2026_9A1_OP1_OP2_OP7_001','case_number':1,
  'case_slug':'case_1_rogs2026_fire_revenue','case_relative_path':'data/finance/case_1_rogs2026_fire_revenue',
  'domain':'finance','category':'finance','source_family_id':'AU_RoGS_2026_Table9A1_FireServiceRevenue','source_id':'RoGS_2026_Table9A1',
  'source':{
    'source_dataset':'Australian Productivity Commission, Report on Government Services 2026',
    'source_instance':'Table 9A.1 (Part D, Section 9): Major sources of fire service organisations revenue',
    'source_table_id':'9A.1','source_filename':ORIGINAL_SOURCE_NAME,
    'source_title':"Major sources of fire service organisations' revenue, 2024-25 dollars",
    'source_url':SRC_URL,'dataset_url':SRC_URL,'source_type':'real_public_report_derived',
    'license':'republication_terms_for_attached_data_table_not_independently_verified',
    'source_sha256':SRC_SHA,
    'source_domain':'finance',
    'modifications':[
      'Preserve the supplied 10 financial-year blocks, 9 jurisdictions and 18 reported measures per year-jurisdiction without adding or recomputing the source totals',
      'Reshape vertically repeated annual blocks and geographic columns into a chronological Year x Jurisdiction panel',
      'Retain source percentage-point units and the literal .. Not applicable marker; never replace .. with zero',
      'Retain the original Aust aggregate independently; do not sum 8 jurisdictions',
      'Add one derived within-jurisdiction published Total revenue growth percentage using the immediately preceding fiscal year',
      'Rebuild a semantically nested two-row merged column header grouping grants, levies, other sources and revenue shares',
      'Preserve original source footnotes and interpretation cautions in a Source Notes sheet'
    ]
  },
  'operations':['OP1','OP2','OP7'],'primary_operation':'OP1',
  'operation_nodes':[
    {'id':'reshape_annual_blocks','operation':'OP1','subtype':'R3','target':'Preserve and reorganize annual x jurisdiction source facts into one record per year-jurisdiction'},
    {'id':'derive_total_revenue_yoy','operation':'OP2','subtype':'D4','target':'Compute change in source-published Total revenue for consecutive financial years within the same jurisdiction'},
    {'id':'rebuild_revenue_header_hierarchy','operation':'OP7','subtype':'T3','target':'Build semantically distinct two-row Excel column headers grouping the revenue sources and composition measures'}
  ],
  'dependency_edges':[],
  'composition_review':{
    'dependency_type':'parallel',
    'dependency_rationales':[],
    'ordering_constraints':['Display years in ascending order; preserve the input jurisdiction column order within each year. The presentation order does not create a DAG dependency.'],
    'parallel_semantic_targets':['reshape_annual_blocks','derive_total_revenue_yoy','rebuild_revenue_header_hierarchy'],
    'checkpoint_review':{
      'status':'available','rationale':'An OP1-only flat Year x Jurisdiction panel has a clear business meaning and permits a one-to-one check of all original facts.',
      'checkpoints':[{'after_node':'reshape_annual_blocks','semantic_result':'Canonical Year x Jurisdiction panel retaining 18 reported source facts per record',
                      'verification_contract':'Reconcile source fact multiset with all original year-region-metric values and preserve 50 .. symbols',
                      'reference_xlsx':'diagnostics/intermediate_reshape_panel.xlsx'}]
    },
    'diagnostic_review':{'suitable':True,'status':'planned','rationale':'Reshape-only oracle and derived-rate-only tasks are semantically definable; full single-operation Gold and independent evaluators have not yet been supplied for all ablation arms.'}
  },
  'composition_notes':'OP2 can derive prior/current source totals directly from each year block; OP7 can construct the grouping from source labels; neither requires that OP1 be materialized first. The Gold formulas referencing a restructured panel are one reference implementation, not semantic dependencies.',
  'structure_tags':['S2','S4'],
  'output_structure_tags':['S1','S3'],
  'input_table_stats':{'num_sheets':1,'used_rows':232,'used_columns':21,'year_blocks':10,'jurisdiction_columns':9,'metric_rows_per_block':18,'original_measure_cells':1620,'numeric_facts':1570,'not_applicable_markers':50,'merged_region_count':8},
  'gold_table_stats':{'num_sheets':2,'data_rows':90,'data_columns':21,'source_measure_columns':18,'derived_columns':1,'derived_cells':81,'original_measure_cells':1620,'header_depth':2,'header_merged_regions':MERGES},
  'difficulty':'L4','split':'example','release_role':'public_demo','dataset_status':'candidate_local_gold_evaluator_mutations_verified_no_agent_trials',
  'rules':{'metric_count':18,'year_count':10,'jurisdiction_count':9,
    'percent_value_semantics':'original percentage points: store e.g. 48.5 as 48.5, never 0.485',
    'source_price_basis':'All reported monetary years are adjusted to 2024-25 dollars; do not adjust again',
    'missing_value_policy':'Literal .. is Not applicable, not zero or blank',
    'zero_policy':'Zero is a genuine observed numeric zero; do not infer ..',
    'yoy_formula':'Revenue_t / Revenue_(t-1) - 1 for the same jurisdiction, using the original source-published Total revenue ($m)',
    'yoy_precision':'unrounded numeric Excel value; display 0.00%',
    'first_year':'YoY blank for 2015-16, no prior-year data',
    'jurisdiction_policy':'NSW, Vic, Qld, WA, SA, Tas, ACT, NT, Aust; Aust is a published aggregate, not the sum of local jurisdictions',
    'header_requirement':'Genuine semantic two-level grouped headers with merged group cells, not color/font-based correctness',
    'preservation':'all 18 original measure values for each year x jurisdiction, including totals, zero, text placeholders and footnotes'},
  'evaluation':{'primary_metric':'Hard Task Success','checker_version':'rogs2026_9a1_panel_v1','numeric_tolerance_abs':1e-9,'numeric_tolerance_rel':1e-11,
    'prompt_mode':'discovery','reference_gold_success':1},
  'prompt_mode':'discovery','prompt_tracks':{'discovery':'instruction.txt','guided':'instruction_guided.txt'},
  'publication_policy':'Candidate public example; not held-out test. Verify the exact workbook reuse conditions before public redistribution.'
}
(CASE/'metadata.json').write_text(json.dumps(M,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')

(CASE/'README.md').write_text(f'''# RoGS 2026 Table 9A.1 — OP1 + OP2 + OP7 (V2.2 preview)\n\nInput: {ORIGINAL_SOURCE_NAME}. Source: {SRC_URL} \n\n**Research case design.** One independent transformation case; not 10 near-duplicate yearly cases. English Discovery and Guided business instructions are provided separately. Do not expose Gold, diagnostic files or reference code to an evaluated agent.\n\n- **Domain:** finance.\n- **Source:** Australian Productivity Commission, Report on Government Services 2026, Table 9A.1.\n- **OP1-R3:** 10 repeated year sections and nine jurisdiction columns to one 90-record annual panel; 18 original source measures per record.\n- **OP2-D4:** within-jurisdiction year-on-year growth of published Total revenue ($m).\n- **OP7-T3:** rebuild grouped merged business headers, preserving distinct levels of grants, levies, other sources and percent shares.\n- **Exact facts preserved:** 1570 numbers and 50 literal `..` markers (Not applicable). The six published revenue share measures remain *percentage points*, not Excel fractions. The `Aust` source series is retained as published.\n- **Dependence review:** `parallel`; no necessary semantic dependency edges among these three OP objectives. An implementation may compute growth after reshaping, but that does not entail a business-data dependency.\n- **Intermediate:** `diagnostics/intermediate_reshape_panel.xlsx` is a verified **OP1-only flat panel**. It is a diagnostic checkpoint, not a required Agent intermediate file. No full ablation suite is claimed.\n- **Source caveats:** all years adjusted to 2024-25 dollars, notes warning about major bushfire events and jurisdiction comparability; original caveats are in Source Notes.\n- **Licence:** this attached workbook's reuse rights are not independently verified, so the example is a candidate preview rather than an assertion of unrestricted redistribution.\n\n## Evaluate\n\n```bash\npython evaluate.py gold_output.xlsx\npython evaluate.py submission.xlsx\npython tests/test_evaluator.py\n```\n\nThe independent evaluator derives expected data from **input.xlsx**, not by blindly comparing bytes to the Gold. It checks original value preservation, correct chronological jurisdiction pairing, derived YoY, two-tier header semantics/merges, and coverage of the source notes. Its constraints match the Discovery business prompt.\n''',encoding='utf-8')

# Gold and case package index.
index={'format_version':'1.0','benchmark':'Table Transformation Benchmark','benchmark_version':'2.2','cases':[{
    'case_id':M['case_id'],'domain':'finance','source_dataset':M['source']['source_dataset'],
    'source_table_id':'9A.1','source_family_id':M['source_family_id'],'operations':M['operations'],
    'structure_tags':M['structure_tags'],'split':'example','release_role':'public_demo',
    'path':M['case_relative_path'],'case_number':1,'case_slug':M['case_slug']
}]}
(ROOT/'data'/'catalog_additions.json').write_text(json.dumps(index,indent=2)+'\n',encoding='utf-8')
(ROOT/'README.md').write_text('''# RoGS 2026 Table 9A.1 — V2.2 preview bundle\n\nIncludes one finance benchmark candidate under `data/finance/case_1_rogs2026_fire_revenue/`.\n\nMain preview: `gold_output.xlsx`, transformation input: `input.xlsx`, English Discovery/Guided prompts, metadata and independent evaluation. See the case README for semantic caveats, original percentage-point units and `..` preservation.\n\nThis is a **local preview only**, not a GitHub commit, official hidden test or verified redistributable public release.\n''',encoding='utf-8')

(DIAG/'audit_report.md').write_text(f'''# Source-to-Gold audit\n\n- Source SHA256: `{SRC_SHA}`\n- Report: Australian Productivity Commission, RoGS 2026, Part D Section 9, Table 9A.1\n- Source URL: {SRC_URL}\n- Input years: {', '.join(sorted(yearblocks))}\n- Jurisdictions: {', '.join(JURS)}\n- Annual measure set: {len(FIELDS)} identical source metric labels and units in all ten blocks\n- Original expected facts: {len(source_traces)} = 10 years × 9 jurisdictions × 18 measures\n- Original numeric facts: {sum(v['kind']=='numeric' for v in source_traces)}\n- Original literal Not-applicable values: {sum(v['kind']=='not_applicable' for v in source_traces)}\n- Output primary rows: {len(rows)}\n- YoY cells with growth: {sum(r['yoy'] is not None for r in rows)}; earliest year nine rows blank\n- Gold semantic merge regions: {MERGES} (excluding title and note-only merges)\n- Fiscal year 2024-25, NSW: Total revenue {bykey[('2024-25','NSW')]['values']['total_revenue']} $m; prior {bykey[('2023-24','NSW')]['values']['total_revenue']} $m; YoY {bykey[('2024-25','NSW')]['yoy']:.10%}.\n- Fiscal year 2024-25, Aust: Total revenue {bykey[('2024-25','Aust')]['values']['total_revenue']} $m; prior {bykey[('2023-24','Aust')]['values']['total_revenue']} $m; YoY {bykey[('2024-25','Aust')]['yoy']:.10%}.\n- Changes: OP1-R3, OP2-D4, OP7-T3 only. Original grant/levy/overall totals remain as published; revenue share original numbers remain percentage point values.\n''',encoding='utf-8')

print(json.dumps({'case':str(CASE),'gold':str(GOLD),'input_facts':len(source_traces),'notapp':sum(x['kind']=='not_applicable' for x in source_traces),'cached_yoy_count':81,'year_count':len(yrs),'region_count':len(JURS),'op7_merges':MERGES,'last_Aust_YoY':bykey[('2024-25','Aust')]['yoy']},indent=2))
