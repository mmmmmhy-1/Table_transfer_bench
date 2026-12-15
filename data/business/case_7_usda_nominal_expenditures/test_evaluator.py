from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from evaluate import evaluate
p=Path(__file__).resolve().parent
def run():
    assert evaluate(p/'gold_output.xlsx')['hard_task_success']==1
    with TemporaryDirectory() as d:
        path=Path(d)/'test.xlsx'
        def trial(fn,expected):
            w=load_workbook(p/'gold_output.xlsx');fn(w.active);w.save(path)
            r=evaluate(path);assert r['hard_task_success']==expected,r
        trial(lambda s:setattr(s['I6'],'value',1),0)
        trial(lambda s:setattr(s['J6'],'value',0.1),0)
        trial(lambda s:setattr(s['J6'],'number_format','0%'),0)
        trial(lambda s:s.unmerge_cells('B3:U3'),0)
        trial(lambda s:setattr(s['B6'],'value',None),0)
        trial(lambda s:setattr(s['A35'],'value',None),0)
        trial(lambda s:setattr(s['J6'],'value','=I6/(I6+T6)'),1)
        def shift(s):
            merges=[str(r) for r in s.merged_cells.ranges]
            for r in merges:s.unmerge_cells(r)
            s.insert_rows(1,2)
            for r in merges:
                a,b,c,d=range_boundaries(r);s.merge_cells(start_row=b+2,start_column=a,end_row=d+2,end_column=c)
        trial(shift,1)
    print('PASS: Gold, 6 negative mutations, 2 equivalent representations')
if __name__=='__main__':run()
