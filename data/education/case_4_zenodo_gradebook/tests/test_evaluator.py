import sys, tempfile, unittest
from pathlib import Path
from openpyxl import load_workbook
P=Path(__file__).resolve().parents[1];sys.path.insert(0,str(P));from evaluate import evaluate
class TestCase(unittest.TestCase):
 def mutate(self,fn,expected=False):
    with tempfile.TemporaryDirectory() as t:
      p=Path(t)/'x.xlsx';w=load_workbook(P/'gold_output.xlsx');fn(w);w.save(p);self.assertEqual(evaluate(p)['passed'],expected)
 def test_gold(self):self.assertTrue(evaluate(P/'gold_output.xlsx')['passed'])
 def test_derived_formula_without_cache(self):self.mutate(lambda w:None,True)
 def test_equivalent_formula(self):self.mutate(lambda w:setattr(w.active['O4'],'value','=F4+G4+H4+I4+J4'),True)
 def test_numeric_constant(self):self.mutate(lambda w:setattr(w.active['O4'],'value',load_workbook(P/'gold_output.xlsx',data_only=True).active['O4'].value),True)
 def test_color_ignored(self):
    from openpyxl.styles import PatternFill
    self.mutate(lambda w:setattr(w.active['A2'],'fill',PatternFill('solid',fgColor='FF0000')),True)
 def test_student(self):self.mutate(lambda w:setattr(w.active['B4'],'value','F02'))
 def test_source(self):self.mutate(lambda w:setattr(w.active['F4'],'value',0))
 def test_original_grade(self):self.mutate(lambda w:setattr(w.active['N4'],'value',100))
 def test_score(self):self.mutate(lambda w:setattr(w.active['O4'],'value','=SUM(F4:I4)'))
 def test_gap(self):self.mutate(lambda w:setattr(w.active['P4'],'value',5))
 def test_status(self):self.mutate(lambda w:setattr(w.active['Q4'],'value','Different'))
 def test_band(self):self.mutate(lambda w:setattr(w.active['R4'],'value','D'))
 def test_summary_count(self):self.mutate(lambda w:setattr(w.active['B201'],'value',191))
 def test_summary_mean(self):self.mutate(lambda w:setattr(w.active['C201'],'value','=AVERAGE(C199:C200)'))
 def test_summary_band(self):self.mutate(lambda w:setattr(w.active['D201'],'value',35))
 def test_summary_share(self):self.mutate(lambda w:setattr(w.active['I201'],'value',4.17))
 def test_percentage_format(self):self.mutate(lambda w:setattr(w.active['I201'],'number_format','0.00'))
 def test_merge(self):self.mutate(lambda w:w.active.unmerge_cells('A4:A145'))
 def test_header(self):self.mutate(lambda w:setattr(w.active['F2'],'value','Other'))
 def test_extra_sheet(self):self.mutate(lambda w:w.create_sheet('Extra'))
 def test_diagnostics(self):
    for m in ('component','classification','oracle_summary'):self.assertTrue(evaluate(P/'diagnostics'/f'{m}_gold.xlsx',m)['passed'])
if __name__=='__main__':unittest.main()
