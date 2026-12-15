from evaluate import ROOT,load_workbook,evaluate
from tempfile import TemporaryDirectory
from pathlib import Path
gold=ROOT/'gold_output.xlsx'
B=load_workbook(gold).active.title=='Gender Comparison'
def trial(change,ok=0,literal=False):
    w=load_workbook(gold,data_only=literal);s=w.active
    change(s)
    with TemporaryDirectory() as d:
        p=Path(d)/'submission.xlsx';w.save(p)
        res=evaluate(p)
        assert res['hard_task_success']==ok,res
def shift(s):
    merges=list(map(str,s.merged_cells.ranges))
    for m in merges:s.unmerge_cells(m)
    s.insert_rows(1)
    from openpyxl.worksheet.cell_range import CellRange
    for m in merges:
        t=CellRange(m);t.shift(row_shift=1);s.merge_cells(str(t))
trial(lambda s:None,1)
trial(shift,1,True)
trial(lambda s:s.unmerge_cells('A5:A10' if B else 'A5:A7'))
trial(lambda s:s.__setitem__('G5' if B else 'C34','=(D5-F5)*100' if B else '=C31+C28+C7'))
trial(lambda s:s.__setitem__('D5' if B else 'E5','=C5/SUM(C5:C9)' if B else '=D5/C6'))
trial(lambda s:setattr(s['D5' if B else 'E5'],'number_format','General'))
trial(lambda s:s.__setitem__('A50','extra'))
trial(lambda s:s.__setitem__('B5','incorrect'))
trial(lambda s:s.__setitem__('C5',0))
trial(lambda s:s.parent.create_sheet('Extra'))
print('PASS: 2 valid and 8 invalid submissions')
