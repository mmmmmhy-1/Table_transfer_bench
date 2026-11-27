import unittest,tempfile,sys
from pathlib import Path
from openpyxl import load_workbook
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from evaluate import check
class Test(unittest.TestCase):
 def test_gold(self):self.assertEqual(check(ROOT/'gold_output.xlsx')['hard_task_success'],1)
 def test_base(self):self.assertEqual(check(ROOT/'diagnostics/intermediate_reshape_detail.xlsx',True)['hard_task_success'],1)
 def mutate(self,fn,valid=False):
  with tempfile.TemporaryDirectory() as d:
   w=load_workbook(ROOT/'gold_output.xlsx');fn(w.active);p=Path(d)/'x.xlsx';w.save(p)
   if valid:self.assertEqual(check(p)['hard_task_success'],1)
   else:
    with self.assertRaises(Exception):check(p)
 def test_wrong_count(self):self.mutate(lambda s:setattr(s['C3'],'value',1329))
 def test_wrong_average(self):self.mutate(lambda s:setattr(s['F3'],'value',0))
 def test_published_total(self):self.mutate(lambda s:setattr(s['D65'],'value',188537))
 def test_missing_band(self):self.mutate(lambda s:setattr(s['B3'],'value',None))
 def test_wrong_group(self):self.mutate(lambda s:setattr(s['A3'],'value','Scotland'))
 def test_missing_merge(self):self.mutate(lambda s:s.unmerge_cells('A3:A11'))
 def test_zero_average(self):self.mutate(lambda s:setattr(s['F19'],'value',0))
 def test_extra_record(self):self.mutate(lambda s:setattr(s['B66'],'value','Extra'))
 def test_valid_color(self):
  from openpyxl.styles import PatternFill
  self.mutate(lambda s:setattr(s['C3'],'fill',PatternFill('solid',fgColor='FFFFFF')),True)
if __name__=='__main__':unittest.main()
