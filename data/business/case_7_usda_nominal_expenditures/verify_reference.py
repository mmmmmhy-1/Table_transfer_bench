from pathlib import Path
from decimal import Decimal
from math import isclose
from openpyxl import load_workbook
from evaluate import evaluate
ROOT=Path(__file__).resolve().parent
def main():
    s=load_workbook(ROOT/'input.xlsx',data_only=True).active
    mid=load_workbook(ROOT/'diagnostics/intermediate_totals.xlsx',data_only=True).active
    g=load_workbook(ROOT/'gold_output.xlsx',data_only=True).active
    lengths=[7,9,3,3]
    for i in range(29):
        raw=[c.value for c in s[i+3]]
        groups=[];pos=1
        for n in lengths:
            groups.append(raw[pos:pos+n]);pos+=n
        totals=[sum(Decimal(str(v)) for v in x) for x in groups]
        midrow=[raw[0]];goldrow=[raw[0]]
        for j,vals in enumerate(groups):
            denominator=totals[j//2*2]+totals[j//2*2+1]
            midrow.extend(vals+[float(totals[j])])
            goldrow.extend(vals+[float(totals[j]),float(totals[j]/denominator) if denominator else None])
        assert [c.value for c in mid[i+3]]==midrow
        for cell,v in zip(g[i+6],goldrow):
            assert isclose(cell.value,v,rel_tol=1e-12,abs_tol=1e-9) if v is not None else cell.value is None
    assert evaluate(ROOT/'gold_output.xlsx')['hard_task_success']==1
    print('PASS: independent Decimal recomputation of 116 totals, 116 shares, preserved facts and checkpoint')
if __name__=='__main__':main()
