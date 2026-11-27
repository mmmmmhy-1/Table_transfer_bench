#!/usr/bin/env python3
"""Gold-valid, style-equivalent-valid and deliberate corruption FAIL checks."""
import sys,tempfile,copy
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
sys.path.insert(0,str(Path(__file__).resolve().parent.parent))
from evaluate import check

HERE=Path(__file__).resolve().parent.parent
base=HERE/'gold_output.xlsx'
assert check(base)['pass'],check(base)
cases={}

def add(name,func,expect):cases[name]=(func,expect)

def setcell(loc,val):
    def edit(wb):wb['Revenue Panel'][loc]=val
    return edit

add('source_number_changed',setcell('C5',99999),False)
add('source_total_changed',setcell('M94',1),False)
add('unallowed_zero_instead_of_NA',None,False)
add('yoy_incorrect',setcell('U14',0.29),False)
add('percent_scaled_by_100',setcell('O5',0.256),False)
add('percent_format_wrong',None,False)
add('broken_semantic_header_merge',None,False)
add('wrong_jurisdiction_order',None,False)
add('missing_annual_row',None,False)
add('omitted_original_source_note',None,False)
add('color_only_change_is_valid',None,True)
add('uncached_standard_formula_is_valid',lambda wb:None,True)

def missing_marker(wb):
    ws=wb['Revenue Panel']
    for row in ws.iter_rows(min_row=5,max_row=94,min_col=3,max_col=20):
        for c in row:
            if c.value=='..':
                c.value=0
                return
    raise AssertionError('No missing marker present')

def bad_fmt(wb):wb['Revenue Panel']['O5'].number_format='0.0%'

def bad_merge(wb):wb['Revenue Panel'].unmerge_cells('C3:F3')

def bad_order(wb):
    ws=wb['Revenue Panel']
    a,b=ws['B5'].value,ws['B6'].value
    ws['B5']=b;ws['B6']=a

def remove_row(wb):wb['Revenue Panel'].delete_rows(40)

def remove_note(wb):wb['Source Notes']['B8']=None

def change_fill(wb):wb['Revenue Panel']['C5'].fill=PatternFill('solid',fgColor='DDEAFA')
for n,f in [('unallowed_zero_instead_of_NA',missing_marker),('percent_format_wrong',bad_fmt),('broken_semantic_header_merge',bad_merge),('wrong_jurisdiction_order',bad_order),('missing_annual_row',remove_row),('omitted_original_source_note',remove_note),('color_only_change_is_valid',change_fill)]:
    cases[n]=(f,cases[n][1])

ok=0
with tempfile.TemporaryDirectory() as tmp:
    for name,(mutation,expected) in cases.items():
        wb=load_workbook(base,data_only=False)
        if mutation:mutation(wb)
        path=Path(tmp)/(name+'.xlsx')
        wb.save(path)
        result=check(path)
        got=result['pass']
        print(f'{name}: actual={got} wanted={expected}; errors={result["errors"][:1]}')
        assert got==expected,(name,result)
        ok+=1
print(f'ALL {ok} regression test cases PASS')
