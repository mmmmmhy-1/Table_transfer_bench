import sys, tempfile, shutil
from pathlib import Path
import openpyxl as x
P=Path(__file__).resolve().parents[1];sys.path.insert(0,str(P))
from evaluate import check as evaluate
assert not evaluate(P/'gold_output.xlsx')
for mode,file in [('hierarchy','intermediate_hierarchy.xlsx'),('growth','intermediate_growth.xlsx'),('oracle_gap','oracle_gap_gold.xlsx')]:assert not evaluate(P/'diagnostics'/file,mode)
with tempfile.TemporaryDirectory() as t:
 p=Path(t)/'mut.xlsx'
 def test(mut,ok=False):
  w=x.load_workbook(P/'gold_output.xlsx');mut(w,w.active);w.save(p);assert (not evaluate(p))==ok, evaluate(p)
 test(lambda w,s:setattr(s['R3'],'value',9999))
 test(lambda w,s:setattr(s['E4'],'value','SMAOA'))
 test(lambda w,s:setattr(s['U37'],'value',0))
 test(lambda w,s:setattr(s['T3'],'value','=R3/Q3-1'))
 test(lambda w,s:setattr(s['S3'],'number_format','General'))
 test(lambda w,s:s.unmerge_cells('A1:E1'))
 test(lambda w,s:setattr(s['F1'],'value',2024))
 test(lambda w,s:setattr(s['D4'],'value','SMAO01'))
 test(lambda w,s:setattr(s['U3'],'value',0))
 test(lambda w,s:w.create_sheet('extra'))
 test(lambda w,s:setattr(s['A65'],'value','extra'))
 test(lambda w,s:setattr(s['B3'],'font',x.styles.Font(color='FF0000')),True)
 test(lambda w,s:setattr(s['S3'],'value',1433/1418-1),True)
 test(lambda w,s:setattr(s['S3'],'value','=S3'),False)
print('PASS: 4 reference checks, 14 regression tests')
