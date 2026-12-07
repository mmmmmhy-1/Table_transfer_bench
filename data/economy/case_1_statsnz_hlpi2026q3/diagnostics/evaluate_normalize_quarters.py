import sys
from pathlib import Path
from openpyxl import load_workbook
ROOT=Path(__file__).resolve().parent.parent

def check(path):
    a=load_workbook(ROOT/'input.xlsx');b=load_workbook(path);errors=[]
    if a.sheetnames!=b.sheetnames:return ['sheet names']
    for x,y in zip(a,b):
        if set(map(str,x.merged_cells.ranges))!=set(map(str,y.merged_cells.ranges)):errors.append('merge mismatch '+x.title)
        for row in x.iter_rows(min_row=1,max_row=max(x.max_row,y.max_row),min_col=1,max_col=max(x.max_column,y.max_column)):
            for c in row:
                v=c.value
                if x.title=='Sheet1' and c.row==7 and c.column in range(3,28,2):v=f'{2000+v.day} Q{v.month//3}'
                if y[c.coordinate].value!=v:errors.append(x.title+'!'+c.coordinate)
    return errors
if __name__=='__main__':
    e=check(sys.argv[1]);print('PASS' if not e else '\n'.join(e));sys.exit(bool(e))
