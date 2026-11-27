"""Source facts and semantic output checks for BLS and synthetic grade profiles."""
from collections import OrderedDict,Counter
from pathlib import Path
import importlib.util
import math
import re

from openpyxl import load_workbook
from scripts.formula_eval import SpreadsheetFormulaEvaluator

DASHES={'–','-','—','−'}


def numeric(value,expected,tolerance=1e-9):
    return type(value) in (int,float) and math.isfinite(value) and math.isclose(value,expected,abs_tol=tolerance,rel_tol=1e-12)


def content(sheet):
    return [cell for cell in sheet._cells.values() if cell.value is not None or cell.data_type=='f']


def percent_scales(fmt):
    return '%' in re.sub(r'"[^"]*"|\\.','',fmt)


def one_decimal(fmt,percent=False):
    part=fmt.split(';')[0]
    part=re.sub(r'\[[^\]]*\]','',part).strip()
    return bool(re.fullmatch(r'(?:#,##0|0)\.0'+('%' if percent else ''),part))


def bls_source(case):
    """Independent openpyxl parser, distinct from the supplied XML source parser."""
    book=load_workbook(Path(case)/'input.xlsx',data_only=True);sheet=book.active
    headers=[r for r in range(1,sheet.max_row+1) if sheet.cell(r,1).value=='State, area, and division']
    assert len(headers)==6
    facts={};keys=[];raw_labels={};industries=[];blocks=[]
    for block,h in enumerate(headers):
        groups=[]
        for first in (2,5):
            industry=sheet.cell(h,first).value
            if not isinstance(industry,str) or not industry.strip() or industry=='0':continue
            mapping={int(sheet.cell(h+1,col).value):col for col in range(first,first+3)}
            assert set(mapping)=={2023,2024,2025}
            groups.append((industry.strip(),mapping));industries.append(industry.strip())
        state=metro=None;block_keys=[];normalized=[]
        for r in range(h+3,headers[block+1] if block+1<len(headers) else sheet.max_row+1):
            label=sheet.cell(r,1).value
            if not isinstance(label,str) or not label.strip() or label.startswith(('Footnotes:','NOTE:','(')) or label=='0':continue
            if not any(sheet.cell(r,c).value is not None for _,mapping in groups for c in mapping.values()):continue
            count=len(label)-len(label.lstrip('\u00a0'))
            level=count//3 if count else int(sheet.cell(r,1).alignment.indent or 0)
            clean=re.sub(r'(?:\s*\(\d+\))+$','',label).strip()
            if level==0:state=clean;metro=None;key=('state',state)
            elif level==1:assert state;metro=clean;key=('metro',state,metro)
            elif level==2:assert state and metro;key=('division',state,metro,clean)
            else:continue
            block_keys.append(key)
            if block==0:raw_labels[key]=label
            for industry,mapping in groups:
                for year,col in mapping.items():
                    value=sheet.cell(r,col).value
                    if isinstance(value,str) and value.strip() in DASHES:value='–'
                    identity=(key,year,industry);assert identity not in facts
                    facts[identity]=value
                    normalized.append({'geography':list(key),'year':year,'industry':industry,'value':value})
        if block==0:keys=block_keys
        else:assert keys==block_keys
        blocks.append(normalized)
    leaf_keys=[key for key in keys if key[0]=='division' or key[0]=='metro' and not any(k[0]=='division' and k[1:3]==key[1:] for k in keys)]
    records=[]
    for key in sorted(leaf_keys,key=lambda k:(k[-1].casefold(),k[1].casefold(),k[2].casefold())):
        for year in (2023,2024,2025):
            values={industry:facts[key,year,industry] for industry in industries}
            missing=type(values['Mining and Logging']) not in (int,float)
            label=raw_labels[key]
            coverage='COMPLETE' if not missing else 'COMBINED' if '(2)' in label else 'PARTIAL' if '(5)' in label else None
            assert coverage
            records.append({'state_section':key[1],'parent_metro':key[2] if key[0]=='division' else key[-1],
                            'area':key[-1],'year':year,'values':values,'coverage':coverage,
                            'published_sector_sum':math.fsum(value for value in values.values() if type(value) in (int,float))})
    assert len(facts)==2013 and len(records)==111 and len(industries)==11
    book.close()
    return records,industries,blocks


def bls_evaluate(case,candidate):
    spec=importlib.util.spec_from_file_location('bls_xml_source_reference',Path(case)/'source_reference.py')
    source=importlib.util.module_from_spec(spec);spec.loader.exec_module(source)
    data=source.source_table(Path(case)/'input.xlsx')
    records=data['records'];industries=data['industries']
    book=load_workbook(candidate,data_only=False,keep_links=False)
    target='Industry Share' if 'industry_share' in Path(case).name else 'Employment'
    assert book.sheetnames==[target] and book.active.sheet_state=='visible','Exactly one visible target worksheet required'
    sheet=book.active;pop=content(sheet);calc=SpreadsheetFormulaEvaluator(sheet)
    found=[cell.row for cell in pop if cell.column==1 and cell.value=='State section']
    assert len(found)==1,'Missing or duplicated geographic header'
    h=found[0];start=h+1;end=start+len(records)-1
    assert h>=2 and max(c.column for c in pop)==17,'Expected one 17-field report'
    assert [sheet.cell(h,c).value for c in (1,2,3)]==['State section','Parent metro','Metropolitan division']
    assert [sheet.cell(h,c).value for c in range(5,16)]==industries
    assert sheet.cell(h,16).value==('Share sum' if target=='Industry Share' else 'Published sector sum')
    assert sheet.cell(h,17).value=='Coverage'
    assert all(isinstance(sheet.cell(h-1,c).value,str) and sheet.cell(h-1,c).value for c in (1,4,5,16))
    merges={f'A{h-1}:C{h-1}',f'D{h-1}:D{h}',f'E{h-1}:O{h-1}',f'P{h-1}:Q{h-1}'}
    checks=0
    for i,record in enumerate(records):
        r=start+i;first=start+i//3*3
        if i%3==0:
            assert [sheet.cell(r,c).value for c in (1,2,3)]==[record['state_section'],record['parent_metro'],record['area']]
            merges.update(f'{col}{first}:{col}{first+2}' for col in 'ABC')
        else:assert all(sheet.cell(r,c).value is None for c in (1,2,3))
        assert sheet.cell(r,4).value in (record['year'],str(record['year'])),'Wrong year order or identity'
        assert sheet.cell(r,17).value==record['coverage'],'Wrong coverage classification'
        for j,industry in enumerate(industries,5):
            raw=record['values'][industry];cell=sheet.cell(r,j);actual=calc.cell(cell.coordinate)
            if type(raw) in (int,float):
                expected=raw/record['published_sector_sum'] if target=='Industry Share' else raw
                assert numeric(actual,expected),f'{cell.coordinate}: wrong value or numeric type'
                assert one_decimal(cell.number_format,target=='Industry Share'),f'{cell.coordinate}: one-decimal display/units required'
                checks+=1
            else:assert actual in (None,'',*DASHES),f'{cell.coordinate}: unavailable Mining must not be numeric'
        aggregate=sheet.cell(r,16)
        assert numeric(calc.cell(aggregate.coordinate),1 if target=='Industry Share' else record['published_sector_sum'])
        assert one_decimal(aggregate.number_format,target=='Industry Share'),'Wrong sum display precision or percentage units'
    actual_merges={str(m) for m in sheet.merged_cells.ranges if m.size['rows']*m.size['columns']>1}
    assert merges<=actual_merges,'Missing semantic header/geography merge'
    for m in sheet.merged_cells.ranges:
        if m.max_row>=h-1 and m.min_row<=end and m.size['rows']*m.size['columns']>1:
            assert str(m) in merges,'Unexpected semantic merge'
    for cell in pop:
        if cell.row>end:
            assert cell.column==1 and isinstance(cell.value,str) and cell.value.startswith(('Source:','Coverage:','Published-sector','Industry shares')),'Unrelated extra row/field'
    if target=='Industry Share':
        assert any(isinstance(c.value,str) and 'partial' in c.value.casefold() and any(term in c.value.casefold() for term in ('published','unavailable')) and any(term in c.value.casefold() for term in ('share','sector')) for c in pop),'PARTIAL denominator explanation missing'
    book.close()
    return {'hard_task_success':1,'errors':[],'area_year_records':len(records),'numeric_sector_cells':checks,
            'coverage_counts':dict(Counter(r['coverage'] for r in records))}


def gcse_source(case):
    book=load_workbook(Path(case)/'input.xlsx',data_only=True,read_only=True)
    sheet=book['Table 3'];facts=OrderedDict();subjects=[];ages=[];sexes=[]
    assert [sheet.cell(1,c).value for c in range(1,8)]==['Category','Year','Subject','Location','Age','Sex','Number sat']
    for category,year,subject,location,age,sex,n,*cumulative in sheet.iter_rows(min_row=2,max_col=16,values_only=True):
        assert category=='GCSE' and location=='Wales' and year in (2025,2026)
        assert len(cumulative)==9 and all(type(v) in (int,float) and math.isfinite(v) for v in [n,*cumulative])
        key=(subject,age,sex,year);assert key not in facts
        facts[key]=[n,*cumulative]
        if subject not in subjects:subjects.append(subject)
        if age not in ages:ages.append(age)
        if sex not in sexes:sexes.append(sex)
    assert len(facts)==372
    book.close();return facts,subjects,ages,sexes


def gcse_evaluate(case,candidate):
    facts,subjects,ages,_=gcse_source(case)
    split='sex_split' in Path(case).name
    book=load_workbook(candidate,data_only=False,keep_links=False)
    expected_sheets=['Female','Male'] if split else ['Independent Grades']
    assert set(book.sheetnames)==set(expected_sheets) and len(book.sheetnames)==len(expected_sheets),'Wrong worksheet identity/count'
    grades=['A* %','A*-A %','A*-B %','A*-C %','A*-D %','A*-E %','A*-F %','A*-G %','A*-U %'] if split else ['A*','A','B','C','D','E','F','G','U']
    checks=0
    for name in expected_sheets:
        sheet=book[name];assert sheet.sheet_state=='visible','Hidden worksheet is forbidden'
        pop=content(sheet);calc=SpreadsheetFormulaEvaluator(sheet);dims=2 if split else 3
        matches=[cell.row for cell in pop if cell.column==1 and cell.value=='Subject' and sheet.cell(cell.row,2).value=='Age']
        assert len(matches)==1,'Missing or duplicated semantic header';h=matches[0]
        assert max(c.column for c in pop)==dims+20,'Unexpected field count'
        merges={f'{col}{h}:{col}{h+2}' for col in ('AB' if split else 'ABC')}
        for year,base in ((2025,dims+1),(2026,dims+11)):
            assert str(sheet.cell(h,base).value)==str(year),'Year heading/order mismatch'
            assert sheet.cell(h+1,base).value=='Number sat'
            assert sheet.cell(h+1,base+1).value==('Cumulative grade share (%)' if split else 'Independent grade share (%)')
            assert [sheet.cell(h+2,base+i).value for i in range(1,10)]==grades
            from openpyxl.utils import get_column_letter as col
            merges.update((f'{col(base)}{h}:{col(base+9)}{h}',f'{col(base)}{h+1}:{col(base)}{h+2}',f'{col(base+1)}{h+1}:{col(base+9)}{h+1}'))
        if not split:assert sheet.cell(h,3).value=='Sex'
        row=h+3
        for subject in subjects:
            first=row
            for age in ages:
                age_start=row
                for sex in ([name] if split else ['Female','Male','Male and Female']):
                    if row==first:assert sheet.cell(row,1).value==subject
                    else:assert sheet.cell(row,1).value is None
                    if split or row==age_start:assert sheet.cell(row,2).value==age
                    else:assert sheet.cell(row,2).value is None
                    if not split:assert sheet.cell(row,3).value==sex
                    for year,base in ((2025,dims+1),(2026,dims+11)):
                        values=facts[subject,age,sex,year]
                        if not split:values=[values[0],values[1]]+[values[i]-values[i-1] for i in range(2,10)]
                        for j,expected in enumerate(values):
                            cell=sheet.cell(row,base+j);actual=calc.cell(cell.coordinate)
                            assert numeric(actual,expected,1e-10),f'{name}!{cell.coordinate}: wrong source/derived value'
                            if j:
                                assert not percent_scales(cell.number_format),'Percentage-point field must not scale by 100'
                                if split:
                                    if j<9:assert bool(re.fullmatch(r'(?:#,##0|0)\.0(?:"%"|\\%)?',cell.number_format.split(';')[0])),'Source one-decimal grade precision required'
                                    else:assert bool(re.fullmatch(r'(?:General|0|#,##0)(?:"%"|\\%)?',cell.number_format)),'A*-U source general/integer display required'
                            checks+=1
                    row+=1
                if not split:merges.add(f'B{age_start}:B{row-1}')
            merges.add(f'A{first}:A{row-1}')
        assert max(c.row for c in pop)==row-1,'Missing/extra data row'
        actual={str(m) for m in sheet.merged_cells.ranges if m.size['rows']*m.size['columns']>1}
        assert merges<=actual,'Missing semantic group merge'
        assert all(str(m) in merges for m in sheet.merged_cells.ranges if m.max_row>=h and m.size['rows']*m.size['columns']>1),'Unexpected semantic merge'
    book.close()
    return {'hard_task_success':1,'errors':[],'source_records':372,'numeric_cells_checked':checks,
            'eligible_source_records':248 if split else 372,'excluded_combined_sex_records':124 if split else 0}


def build_bls_gold(case,output):
    """Portable reference builder using the project's declared Python dependencies."""
    from openpyxl import Workbook
    from openpyxl.styles import Font,PatternFill,Alignment
    from openpyxl.utils import get_column_letter as col
    records,industries,_=bls_source(case)
    share='industry_share' in Path(case).name
    book=Workbook();sheet=book.active;sheet.title='Industry Share' if share else 'Employment'
    for area in ('A1:Q1','A2:Q2','A3:C3','D3:D4','E3:O3','P3:Q3'):sheet.merge_cells(area)
    sheet['A1']='BLS annual-average employment by published sector'
    sheet['A2']='PARTIAL shares refer only to available published sectors' if share else 'Employment values in thousands; original year/area correspondence retained'
    for address,value in {'A3':'GEOGRAPHY','D3':'YEAR','E3':'PUBLISHED INDUSTRY SHARES' if share else 'EMPLOYMENT BY INDUSTRY','P3':'DERIVED',
                          'A4':'State section','B4':'Parent metro','C4':'Metropolitan division','P4':'Share sum' if share else 'Published sector sum','Q4':'Coverage'}.items():sheet[address]=value
    for c,name in enumerate(industries,5):sheet.cell(4,c,name)
    for i,record in enumerate(records,5):
        if (i-5)%3==0:
            for c,value in enumerate((record['state_section'],record['parent_metro'],record['area']),1):
                sheet.cell(i,c,value);sheet.merge_cells(start_row=i,end_row=i+2,start_column=c,end_column=c)
        sheet.cell(i,4,record['year']);sheet.cell(i,17,record['coverage'])
        for c,industry in enumerate(industries,5):
            value=record['values'][industry]
            if type(value) in (int,float):value=value/record['published_sector_sum'] if share else value
            else:value='–'
            sheet.cell(i,c,value).number_format='0.0%' if share else '#,##0.0'
        sheet.cell(i,16,1 if share else record['published_sector_sum']).number_format='0.0%' if share else '#,##0.0'
    for row,text in ((117,'Source: U.S. Bureau of Labor Statistics, annual averages Table 2.'),
                     (118,'Coverage: COMPLETE = separately published; COMBINED = Mining in Construction; PARTIAL = Mining unavailable.'),
                     (119,'Industry shares are relative to available published sectors only.' if share else 'Published-sector sums may differ from the rounded official Total.')):
        sheet.merge_cells(start_row=row,end_row=row,start_column=1,end_column=17);sheet.cell(row,1,text)
    for row in sheet:
        for cell in row:
            cell.font=Font(name='Arial',size=10,color='243746')
            cell.alignment=Alignment(vertical='center',wrap_text=True)
            if cell.row in (3,4):cell.fill=PatternFill('solid',fgColor='D9E8EF')
    for c in range(1,18):sheet.column_dimensions[col(c)].width=32 if c<=3 else 19
    sheet.row_dimensions[4].height=70;sheet.freeze_panes='E5'
    book.save(output)
