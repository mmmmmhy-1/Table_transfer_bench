from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
from evaluate import evaluate
p=Path(__file__).resolve().parent
def run():
    assert evaluate(p/'gold_output.xlsx')['hard_task_success']==1
    with TemporaryDirectory() as d:
        path=Path(d)/'test.xlsx'
        def trial(fn,expected):
            w=load_workbook(p/'gold_output.xlsx');fn(w.active);w.save(path)
            r=evaluate(path);assert r['hard_task_success']==expected,r
        trial(lambda s:setattr(s['G7'],'value',12345),0)
        trial(lambda s:s.unmerge_cells('C3:J3'),0)
        trial(lambda s:s.unmerge_cells('E5:G5'),0)
        trial(lambda s:setattr(s['E5'],'value',12345),0)
        trial(lambda s:setattr(s['A5'],'value','Frequency'),0)
        trial(lambda s:setattr(s['G7'],'number_format','0%'),0)
        trial(lambda s:setattr(s['C7'],'value',None),0)
        trial(lambda s:setattr(s['G7'],'value','=(F7-D7)/D7'),1)
        def shift(s):
            merges=[str(r) for r in s.merged_cells.ranges]
            from openpyxl.utils.cell import range_boundaries
            for r in merges:s.unmerge_cells(r)
            s.insert_rows(1,2)
            for r in merges:
                a,b,c,d=range_boundaries(r);s.merge_cells(start_row=b+2,start_column=a,end_row=d+2,end_column=c)
        trial(shift,1)
    print('PASS: Gold, 7 negative mutations, 2 equivalent representations')
if __name__=='__main__':run()
