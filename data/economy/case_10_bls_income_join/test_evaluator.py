from evaluate import ROOT,evaluate,load_workbook
from tempfile import TemporaryDirectory
from pathlib import Path
def trial(change,ok=0):
    w=load_workbook(ROOT/'gold_output.xlsx',data_only=True);s=w.active
    change(s)
    with TemporaryDirectory() as d:
        p=Path(d)/'submission.xlsx';w.save(p)
        res=evaluate(p)
        assert res['hard_task_success']==ok,res
def shift(s):
    spans=list(map(str,s.merged_cells.ranges))
    for a in spans:s.unmerge_cells(a)
    s.insert_rows(1)
    from openpyxl.worksheet.cell_range import CellRange
    for a in spans:
        t=CellRange(a);t.shift(row_shift=1);s.merge_cells(str(t))
def setcell(a,x):trial(lambda s:s.__setitem__(a,x))
w=load_workbook(ROOT/'gold_output.xlsx')
mode={'Spending Mix':'A','Income and Spending':'B','Income Detail':'C'}[w.active.title]
assert evaluate(ROOT/'gold_output.xlsx')['hard_task_success']
trial(lambda s:None,1)
trial(shift,1)
trial(lambda s:s.parent.create_sheet('Extra'))
def lose(s):
    from evaluate import marked
    t=next(t for row in s for t in row if marked(t) and '%' not in t.number_format)
    t.number_format='#,##0'
trial(lose)
setcell('A910','Unexpected')
if mode=='A':
    trial(lambda s:s.unmerge_cells('C3:D3'))
    setcell('B5',81905);setcell('D6',14.4);setcell('D18','=100*(B18-C18)')
    setcell('A16','Other')
    def move(s):
        s.unmerge_cells('A16:D16');s.move_range('A16:D31',rows=3,cols=2);s.merge_cells('C19:F19')
    trial(move,1)
elif mode=='B':
    trial(lambda s:s.unmerge_cells('F3:I3'))
    setcell('O6',391);setcell('F6',6971);setcell('H6','=G6-F6');setcell('I6','=F6/G6')
    setcell('N6',282373);setcell('A5','Duplicate')
else:
    setcell('E4',0);setcell('F12',999999);setcell('H4',14.4)
    setcell('A13','Housing');setcell('B13',None)
    def zero(s):next(t for row in s for t in row if t.value=='c/').value=0
    trial(zero)
trial(lambda s:setattr(s[{'A':'D6','B':'I6','C':'H4'}[mode]],'number_format','General'))
print('PASS',mode,'valid and invalid submissions')
