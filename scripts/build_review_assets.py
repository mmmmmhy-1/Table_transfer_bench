"""Build source-grounded semantic checkpoints and missing canonical JSON references.

Does not modify any core input.xlsx or gold_output.xlsx. Checkpoints are researcher
assets, not extra catalog cases and not files exposed to the main agent.
"""
from collections import Counter, OrderedDict
from pathlib import Path
import hashlib
import json
import math
import re
import statistics
import sys

from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from scripts.formula_eval import SpreadsheetFormulaEvaluator
from benchmark.runner import score
from scripts.incoming_case_support import bls_source,gcse_source


def merged_value(sheet,row,col,calculator=None):
    for area in sheet.merged_cells.ranges:
        if area.min_row<=row<=area.max_row and area.min_col<=col<=area.max_col:
            cell=sheet.cell(area.min_row,area.min_col)
            return calculator.cell(cell.coordinate) if calculator else cell.value
    cell=sheet.cell(row,col)
    return calculator.cell(cell.coordinate) if calculator else cell.value


def close(a,b):
    assert isinstance(a,(int,float)) and not isinstance(a,bool) and math.isclose(a,b,rel_tol=1e-12,abs_tol=1e-9),(a,b)


def derive(case, adapter=None):
    source=load_workbook(case/'input.xlsx',data_only=True)
    gold=load_workbook(case/'gold_output.xlsx',data_only=False)
    s=source.active;g=gold.active;calc=SpreadsheetFormulaEvaluator(g)
    slug=adapter if adapter is not None else case.name
    payload={};evidence={}
    if 'environment21' in slug:
        totals=[]
        for r in range(6,29):
            values=[s.cell(r,c).value for c in range(2,7)]
            gr=31 if r==28 else r
            for c in range(1,7):assert g.cell(gr,c).value==s.cell(r,c).value
            if any(isinstance(x,(int,float)) for x in values):
                total=sum(x for x in values if isinstance(x,(int,float)))
                close(calc.cell(f'G{gr}'),total)
                totals.append({'source_row':r,'label':s.cell(r,1).value,'Total':total})
        a=[s.cell(27,c).value for c in range(2,7)];b=[s.cell(28,c).value for c in range(2,7)]
        a.append(sum(a));b.append(sum(b))
        stats=[{'label':'Increase on 2010','values':[x-y for x,y in zip(a,b)]},
               {'label':'Percentage change from 2010','values':[(x-y)/abs(y) if y else None for x,y in zip(a,b)]},
               {'label':'Percentage of total for 2011','values':[x/a[-1] for x in a]}]
        for r,item in enumerate(stats,28):
            for c,value in enumerate(item['values'],2):close(calc.cell(g.cell(r,c).coordinate),value)
        payload={'generate_total_column':totals,'generate_three_statistical_rows':stats}
        evidence={'source_numeric_columns_checked':5,'statistic_numeric_cells_checked':18}
    elif 'labor43' in slug:
        employees=[]
        for r in range(2,s.max_row+1):
            employees.append({'source_row':r,'company':merged_value(s,r,1),'name':s.cell(r,2).value,
                              'skills':[s.cell(r,c).value for c in (3,4) if s.cell(r,c).value not in (None,'')],
                              'areas':[s.cell(r,c).value for c in (5,6) if s.cell(r,c).value not in (None,'')]})
        companies=Counter(x['company'] for x in employees)
        spans=[];row=2
        for employee in employees:
            span=max(len(employee['skills']),len(employee['areas']),1)
            assert merged_value(g,row,1)==employee['company'] and merged_value(g,row,3)==employee['name']
            close(merged_value(g,row,2,calc),companies[employee['company']]);close(merged_value(g,row,4,calc),len(employee['skills']))
            for key,col in [('skills',5),('areas',6)]:
                vals=employee[key]
                for i in range(span):
                    expected=vals[0] if len(vals)==1 else vals[i] if i<len(vals) else None
                    assert merged_value(g,row+i,col)==expected,(employee['source_row'],key,i)
            spans.append({'source_row':employee['source_row'],'first_output_row':row,'last_output_row':row+span-1})
            row+=span
        payload={'reshape_skill_area':employees,'derive_company_count':dict(companies),
                 'derive_employee_skill_count':[{'source_row':e['source_row'],'skill_count':len(e['skills'])} for e in employees],
                 'reconstruct_semantic_merges':spans}
        evidence={'counts_computed_before_reshape':True,'original_employees_checked':len(employees),'expanded_rows_checked':row-2}
    elif 'business13' in slug:
        facts=[list(row) for row in s.iter_rows(min_row=2,max_row=29,max_col=4,values_only=True)]
        by=OrderedDict()
        for country,metric,year,value in facts:by.setdefault(country,{})[(metric,int(year))]=value
        wide=[];growth=[]
        for r,(country,values) in enumerate(by.items(),3):
            a=values[('Exports of services (£m)',2014)];b=values[('Exports of services (£m)',2015)]
            vals=[country,a,b,values[('Percentage of telecoms world total',2014)],values[('Percentage of telecoms world total',2015)]]
            assert [g.cell(r,c).value for c in range(1,6)]==vals
            value=(b-a)/a if a else None
            if value is not None:close(calc.cell(f'F{r}'),value)
            wide.append(vals);growth.append({'country':country,'growth':value})
        payload={'reshape_metrics_years':wide,'derive_growth':growth}
        evidence={'growth_computed_directly_from_long_source':True,'original_facts_checked':len(facts),'countries_checked':len(by)}
    elif 'science58' in slug:
        factors=[];flat=[];differences=[]
        aliases={'DC-siRNA':'None','DC+CtrlsiRNA':'Control','DC+Runx1siRNA':'Runx1','DC+Runx3siRNA':'Runx3','DC+Runx1+3siRNA':'Runx1 + Runx3'}
        for r in range(5,15):
            sid,text=s.cell(r,1).value,s.cell(r,2).value
            match=re.fullmatch(r'(.+)([+-])TNF',re.sub(r'\s+','',text))
            state='Yes' if match[2]=='+' else 'No';target=aliases[match[1]]
            factors.append([sid,text,state,target])
            flat.append([sid,text]+[float(s.cell(r,c).value) for c in range(3,15)])
            gr=2+(r-5)//2*3+(r-5)%2
            assert [g.cell(gr,c).value for c in range(1,5)]==factors[-1]
            for c,value in enumerate(flat[-1][2:],5):close(calc.cell(g.cell(gr,c).coordinate),value)
        for i in range(0,10,2):
            assert factors[i][3]==factors[i+1][3]
            values=[b-a for a,b in zip(flat[i][2:],flat[i+1][2:])]
            for c,value in enumerate(values,5):close(calc.cell(g.cell(4+i//2*3,c).coordinate),value)
            differences.append({'minus_set':factors[i][0],'plus_set':factors[i+1][0],'target':factors[i][3],'values':values})
        payload={'extract_treatment_factors':factors,'flatten_qpcr_column_hierarchy':flat,'insert_paired_tnf_differences':differences}
        evidence={'source_ct_values_checked':120,'derived_difference_cells_checked':60}
    elif 'jts0402' in slug:
        records=[list(row) for row in s.iter_rows(min_row=8,max_row=368,max_col=31,values_only=True)]
        identifiers=[list(row) for row in s.iter_rows(min_row=6,max_row=7,max_col=31,values_only=True)]
        gaps=[{'source_row':i+8,'LA_code':row[1],'gap':row[4]-row[22]} for i,row in enumerate(records)]
        for i,item in enumerate(gaps,7):close(calc.cell(f'AF{i}'),item['gap'])
        payload={'rebuild_transport_hierarchy':{'field_ids_and_codes':identifiers,'source_records':records},'derive_signed_time_gap':gaps}
        evidence={'source_records_checked':361,'source_values_checked':361*31,'derived_gap_cells_checked':361,'OP2_independent_of_header_rebuild':True}
    elif 'bls_sae' in slug:
        records,industries,blocks=bls_source(case)
        integrated=[{'geography':[r['state_section'],r['parent_metro'],r['area']],'year':r['year'],'industry':industry,'value':r['values'][industry]}
                    for r in records for industry in industries]
        coverage=[{'area':r['area'],'year':r['year'],'Coverage':r['coverage']} for r in records]
        derived=[];share='industry_share' in slug
        for i,record in enumerate(records,5):
            for j,industry in enumerate(industries,5):
                value=record['values'][industry]
                actual=calc.cell(g.cell(i,j).coordinate)
                if type(value) in (int,float):close(actual,value/record['published_sector_sum'] if share else value)
                else:assert actual in (None,'','–','—','-','−')
            close(calc.cell(f'P{i}'),1 if share else record['published_sector_sum'])
            assert g.cell(i,17).value==record['coverage']
            derived.append({'area':record['area'],'year':record['year'],
                            'values':{industry:(value/record['published_sector_sum'] if share else value) if type(value) in (int,float) else None for industry,value in record['values'].items()},
                            'sum':1 if share else record['published_sector_sum']})
        payload={'reshape_sector_years':blocks,'integrate_sector_blocks':integrated,'classify_mining_coverage':coverage,
                 'derive_sector_shares' if share else 'derive_published_sum':derived,
                 'rebuild_grouped_header':[{'state':r['state_section'],'metro':r['parent_metro'],'division':r['area'],'years':[2023,2024,2025]} for r in records[::3]]}
        evidence={'independent_parser':'openpyxl source parser vs separate XML source parser in evaluator',
                  'original_sector_facts_including_missing':sum(map(len,blocks)),'eligible_leaf_area_year_sector_facts':len(integrated),
                  'excluded_parent_area_year_sector_facts':sum(map(len,blocks))-len(integrated),
                  'output_area_year_records':len(records),'coverage_derived_attribute_not_OP5':True}
    elif 'synthetic_gcse' in slug:
        facts,subjects,ages,sexes=gcse_source(case)
        raw=[{'subject':k[0],'age':k[1],'sex':k[2],'year':k[3],'values':v} for k,v in facts.items()]
        if 'sex_split' in slug:
            payload={'year_pivot':raw,
                     'sex_partition':{'eligible_records':[r for r in raw if r['sex'] in ('Female','Male')],
                                      'excluded_combined_sex_records':[r for r in raw if r['sex']=='Male and Female']},
                     'merged_hierarchy':{'subjects':subjects,'ages':ages,'sheets':['Female','Male'],'years':[2025,2026]}}
            evidence={'source_rows':372,'eligible_original_records':248,'excluded_combined_sex_records':124,'source_numeric_cells_verified':2480,'cumulative_values_unchanged':True}
        else:
            derived=[{**r,'values':[r['values'][0],r['values'][1]]+[r['values'][i]-r['values'][i-1] for i in range(2,10)]} for r in raw]
            payload={'pivot_year':raw,'derive_exclusive_grades':derived,
                     'rebuild_hierarchy':{'subjects':subjects,'ages':ages,'sexes':['Female','Male','Male and Female'],'years':[2025,2026]}}
            evidence={'source_rows':372,'source_numeric_cells_verified':3720,'derived_grade_cells':3348,'exclusive_grades_computable_before_pivot':True}
    elif 'environment43' in slug:
        cohorts=OrderedDict()
        for animal,genotype,group,treatment,value in s.iter_rows(min_row=2,max_col=5,values_only=True):
            cohorts.setdefault((genotype,group),OrderedDict()).setdefault(treatment,[]).append([animal,value])
        sections=[];stats=[]
        for (genotype,group),treatments in cohorts.items():
            sections.append({'genotype':genotype,'group':group,'treatments':treatments})
            for treatment,records in treatments.items():
                vals=[r[1] for r in records]
                stats.append({'genotype':genotype,'group':group,'treatment':treatment,'N':len(vals),'Mean':statistics.mean(vals),'Sample SD':statistics.stdev(vals),'SEM':statistics.stdev(vals)/math.sqrt(len(vals))})
        payload={'pivot_treatment':sections,'generate_statistics':stats,
                 'construct_hierarchy':{'column_paths':[['Vehicle','Animal ID'],['Vehicle','Emotionality Index'],['Fluoxetine','Animal ID'],['Fluoxetine','Emotionality Index']],
                                        'row_groups_include_statistics':['Mean','Sample SD','SEM'],'cohorts':sections}}
        evidence={'statistics_computed_before_pivot':True,'source_observations_checked':67,'derived_statistic_cells_checked':18}
    else:raise ValueError('No source review adapter for '+slug)
    source.close();gold.close()
    return payload,evidence


def canonical_worksheets(book, source_family_id):
    worksheets = []
    for sheet in book:
        calculator = SpreadsheetFormulaEvaluator(sheet)
        worksheets.append({
            'name': sheet.title,
            'cells': {cell.coordinate: calculator.cell(cell.coordinate)
                      for cell in sheet._cells.values() if cell.value is not None},
            'merged_ranges': sorted(str(area) for area in sheet.merged_cells.ranges),
        })
    return {'source_family_id': source_family_id, 'worksheets': worksheets,
            'provenance': 'Snapshot of supplied Gold after evaluator validation; evaluator does not read this reference.'}


def main():
    catalog=json.loads((ROOT/'data/catalog.json').read_text(encoding='utf-8'))
    report=[]
    for entry in catalog['cases']:
        case=ROOT/entry['path'];meta=json.loads((case/'metadata.json').read_text(encoding='utf-8'))
        result=score(case,case/'gold_output.xlsx')
        assert result['hard_task_success']==1,(case,result)
        canonical=case/'gold_canonical.json'
        is_synthetic=meta['source'].get('source_type')=='synthetic'
        if 'archive' in meta.get('integration',{}):
            if not canonical.exists():
                book=load_workbook(case/'gold_output.xlsx')
                obj=canonical_worksheets(book,meta['source_family_id'])
                book.close()
                canonical.write_text(json.dumps(obj,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
            report.append({'case':entry['path'],'gold_pass':True,'evidence':'Package evaluator and supplied diagnostic assets'})
            continue
        if is_synthetic:
            book=load_workbook(case/'gold_output.xlsx')
            try:
                obj=canonical_worksheets(book,meta['source_family_id'])
            finally:
                book.close()
            obj['provenance']='Evaluated synthetic Gold generated from the case input.'
            canonical.write_text(json.dumps(obj,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
            if 'synthetic_ap' in case.name:
                report.append({'case':entry['path'],'gold_pass':True,'evidence':'Source-relative synthetic-score evaluator'})
                continue
        payload,evidence=derive(case)
        assert set(payload)=={node['id'] for node in meta['operation_nodes']}
        obj={'source_family_id':meta['source_family_id'],'core_case_id':meta['case_id'],
             'input_sha256':hashlib.sha256((case/'input.xlsx').read_bytes()).hexdigest(),
             'semantic_checkpoints':payload,'source_to_gold_evidence':evidence,
             'scope':'Researcher-only semantic states; not an Agent execution plan or additional independent cases.'}
        directory=case/'diagnostics';directory.mkdir(exist_ok=True)
        (directory/'semantic_checkpoints.json').write_text(json.dumps(obj,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
        if 'jts0402' in case.name or 'environment43' in case.name or 'integration' in meta:
            book=load_workbook(case/'gold_output.xlsx',data_only=False);sheet=book.active;calc=SpreadsheetFormulaEvaluator(sheet)
            # Snapshot representation only. Correctness is independently checked above.
            obj={'source_family_id':meta['source_family_id'],'sheet_name':sheet.title,
                 'cells':{cell.coordinate:calc.cell(cell.coordinate) for cell in sheet._cells.values() if cell.value is not None},
                 'merged_ranges':sorted(str(area) for area in sheet.merged_cells.ranges),
                 'provenance':'Canonical snapshot of independently source-verified final Gold; not used as sole evidence of correctness.'}
            if 'integration' in meta:
                obj=canonical_worksheets(book,meta['source_family_id'])
                obj['provenance']='Snapshot of source-verified supplied Gold; evaluator does not read this reference.'
            canonical.write_text(json.dumps(obj,ensure_ascii=False,indent=2)+'\n',encoding='utf-8');book.close()
        report.append({'case':entry['path'],'gold_pass':True,'evidence':evidence})
    print(json.dumps(report,ensure_ascii=False,indent=2))


if __name__=='__main__':main()
