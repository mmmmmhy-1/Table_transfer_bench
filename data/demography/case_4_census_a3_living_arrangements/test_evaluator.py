from evaluate import ROOT,load_workbook,evaluate
from tempfile import TemporaryDirectory
from pathlib import Path
gold=ROOT/'gold_output.xlsx'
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
trial(lambda s:s.__setitem__('C6','=SUM(D6,H6,J6,L6)'),1)
trial(lambda s:s.unmerge_cells('A6:A13'))
trial(lambda s:s.unmerge_cells('F3:K3'))
trial(lambda s:s.__setitem__('C6','=D6+F6+H6+J6+L6'))
trial(lambda s:s.__setitem__('F6','=H6'))
trial(lambda s:s.__setitem__('I6','=H6/F6'))
trial(lambda s:s.__setitem__('G13','=SUM(G6:G12)/7'))
trial(lambda s:s.__setitem__('D18','=SUM(D13:D17)'))
trial(lambda s:s.__setitem__('B28','Grand Total'))
trial(lambda s:setattr(s['M6'],'number_format','General'))
trial(lambda s:s.parent.create_sheet('Extra'))
print('PASS: 3 valid and 10 invalid submissions')
