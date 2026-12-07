from pathlib import Path
import sys, tempfile, unittest
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from evaluate import evaluate
class Tests(unittest.TestCase):
 def test_gold(self): self.assertTrue(evaluate(ROOT/'gold_output.xlsx',ROOT/'gold_canonical.json')['success'])
 def run_mutation(self,change,expected):
  w=load_workbook(ROOT/'gold_output.xlsx',data_only=True);s=w.active;change(s)
  with tempfile.TemporaryDirectory() as t:
   p=Path(t)/'a.xlsx';w.save(p);self.assertEqual(evaluate(p,ROOT/'gold_canonical.json')['success'],expected)
 def test_bad_value(self):self.run_mutation(lambda s:setattr(s['D4'],'value',99999),False)
 def test_bad_id(self):self.run_mutation(lambda s:setattr(s['B4'],'value','wrong'),False)
 def test_bad_header(self):self.run_mutation(lambda s:setattr(s['B3'],'value','Wrong'),False)
 def test_bad_merge(self):self.run_mutation(lambda s:s.unmerge_cells(str(next(m for m in s.merged_cells.ranges if m.min_row==1 and m.min_col==1))),False)
 def test_style_equivalence(self):self.run_mutation(lambda s:setattr(s['D4'],'fill',PatternFill('solid',fgColor='FF0000')),True)
if __name__=='__main__':unittest.main()
