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
ab=load_workbook(ROOT/'gold_output.xlsx').active.title=='Housing Structure'
assert evaluate(ROOT/'gold_output.xlsx')['hard_task_success']
trial(lambda s:None,1)
trial(shift,1)
trial(lambda s:s.parent.create_sheet('Extra'))
trial(lambda s:s.unmerge_cells('A3:C3' if ab else 'B3:C3'))
setcell('A247','Extra row')
setcell('D6' if ab else 'B6',0)
def replace(s,token):
    t=next(t for row in s for t in row if t.value==token)
    t.value=0
for token in ['d/','b/','n.a.']:trial(lambda s:replace(s,token))
if ab:
    setcell('B5','I');setcell('F5',1);setcell('F7','=D7/D5');setcell('C6',3);setcell('E5',33.9)
    trial(lambda s:s.unmerge_cells('J5:J246'))
    trial(lambda s:setattr(s['F6'],'number_format','General'))
else:
    setcell('G5','Use with caution');setcell('B250',161);setcell('C251',70/232);setcell('A248','Other')
    setcell('H7','Housing');setcell('B253',232)
    def move_summary(s):
        s.unmerge_cells('A248:C248')
        s.move_range('A248:C253',rows=3,cols=2)
        s.merge_cells('C251:E251')
    trial(move_summary,1)
def swap(s):
    rows=[r for r in range(5,247) if str(s.cell(r,1).value).startswith("Maintenance and repair services")]
    assert len(rows)==3
    col=4 if ab else 2
    x,y=[s.cell(i,col) for i in rows[:2]]
    x.value,y.value=y.value,x.value
trial(swap)
print('PASS: equivalent and invalid submissions')
