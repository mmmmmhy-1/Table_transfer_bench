import sys,tempfile,unittest
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
ROOT=Path(__file__).resolve().parent.parent
sys.path.insert(0,str(ROOT));from evaluate import check
sys.path.insert(0,str(ROOT/'diagnostics'));from evaluate_normalize_quarters import check as check_dates
class TestEvaluator(unittest.TestCase):
    def edit(self,fun,accept=False):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'result.xlsx';w=load_workbook(ROOT/'gold_output.xlsx');fun(w);w.save(p)
            self.assertEqual(not check(p),accept)
    def test_gold(self):self.assertEqual(check(ROOT/'gold_output.xlsx'),[])
    def test_reformatted(self):self.edit(lambda w:setattr(w.active['C3'],'fill',PatternFill('solid',fgColor='FFFFFF')),True)
    def test_uncached(self):self.edit(lambda w:None,True)
    def test_values(self):self.edit(lambda w:setattr(w.active['P3'],'value',-0.6),True)
    def test_quarter(self):self.edit(lambda w:setattr(w.active['A3'],'value','2026 Q3'))
    def test_original(self):self.edit(lambda w:setattr(w.active['B3'],'value',7.5))
    def test_rate_scale(self):self.edit(lambda w:setattr(w.active['B3'],'value',0.074))
    def test_percentage_format(self):self.edit(lambda w:setattr(w.active['B3'],'number_format','0.0%'))
    def test_gap_sign(self):self.edit(lambda w:setattr(w.active['P3'],'value','=J3-F3'))
    def test_gap_reference(self):self.edit(lambda w:setattr(w.active['P3'],'value','=F5-J5'))
    def test_merge(self):self.edit(lambda w:w.active.unmerge_cells('B1:E1'))
    def test_label(self):self.edit(lambda w:setattr(w.active['B2'],'value','Wrong series'))
    def test_extra_row(self):self.edit(lambda w:setattr(w.active['A16'],'value','Extra'))
    def test_extra_sheet(self):self.edit(lambda w:w.create_sheet('Extra'))
    def test_checkpoint(self):self.assertEqual(check_dates(ROOT/'diagnostics/intermediate_normalize_quarters.xlsx'),[])
    def test_bad_checkpoint(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'bad.xlsx';w=load_workbook(ROOT/'diagnostics/intermediate_normalize_quarters.xlsx');w['Sheet1']['C7']='2026 Q3';w.save(p);self.assertTrue(check_dates(p))
if __name__=='__main__':unittest.main()
