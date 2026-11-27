#!/usr/bin/env python3
"""Rebuild Case 2 Gold directly from the synthetic GCSE-style Table 3.

No independent/exclusive grade shares are derived: all cumulative percentage
cells and Number sat values are copied exactly from the source rows.
"""
from __future__ import annotations

from collections import OrderedDict
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
GRADES = ['A* %','A*-A %','A*-B %','A*-C %','A*-D %','A*-E %','A*-F %','A*-G %','A*-U %']
YEARS = (2025, 2026)
SEXES = ('Female', 'Male')
NAVY = '18324A'
TEAL = '197F86'
PURPLE = '7160A3'
INK = '233244'

def paint(cell, bg=None, color=INK, bold=False, size=10):
    cell.font = Font(name='Aptos', size=size, bold=bold, color=color)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    if bg:
        cell.fill = PatternFill('solid', fgColor=bg)

def build():
    wb = load_workbook(ROOT / 'input.xlsx', data_only=True, read_only=True)
    assert 'Table 3' in wb.sheetnames
    s = wb['Table 3']
    header = [s.cell(1, j).value for j in range(1, 17)]
    assert header == ['Category', 'Year', 'Subject', 'Location', 'Age', 'Sex', 'Number sat'] + GRADES

    records = {}
    subjects = []
    ages = []
    for row in s.iter_rows(min_row=2, max_col=16, values_only=True):
        category, year, subject, location, age, sex, n, *cumulative = row
        assert category == 'GCSE' and location == 'Wales' and year in YEARS
        assert sex in ('Female', 'Male', 'Male and Female')
        assert len(cumulative) == 9 and cumulative[-1] == 100
        assert all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in [n] + cumulative)
        k = (subject, age, sex, year)
        assert k not in records, k
        records[k] = (n, *cumulative)
        if subject not in subjects:
            subjects.append(subject)
        if age not in ages:
            ages.append(age)
    assert len(records) == 372 and len(subjects) == 31 and len(ages) == 2

    out = Workbook()
    out.remove(out.active)
    for sex in SEXES:
        ws = out.create_sheet(sex)
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 80
        ws.freeze_panes = 'C6'
        ws.merge_cells('A1:V1')
        title = ws['A1']; title.value = 'SYNTHETIC GCSE  |  CUMULATIVE GRADE DISTRIBUTION'
        paint(title, NAVY, 'FFFFFF', True, 15)
        ws.row_dimensions[1].height = 38
        ws.merge_cells('A2:V2')
        sub = ws['A2']; sub.value = f'Original cumulative grade bands | 2025 and 2026 | {sex}'
        paint(sub, 'E7EFF5', NAVY)
        ws.row_dimensions[2].height = 27
        for r in (3, 4, 5):
            ws.row_dimensions[r].height = 30
        for c in range(1, 23):
            ws.column_dimensions[get_column_letter(c)].width = 22
        ws.column_dimensions['A'].width = 29
        ws.column_dimensions['B'].width = 16

        for col, name in ((1, 'Subject'), (2, 'Age')):
            ws.merge_cells(start_row=3, start_column=col, end_row=5, end_column=col)
            c = ws.cell(3, col, name)
            paint(c, NAVY, 'FFFFFF', True)

        for year, base in ((2025, 3), (2026, 13)):
            ws.merge_cells(start_row=3, start_column=base, end_row=3, end_column=base+9)
            top = ws.cell(3, base, str(year))
            paint(top, TEAL if year == 2025 else PURPLE, 'FFFFFF', True, 12)
            ws.merge_cells(start_row=4, start_column=base, end_row=5, end_column=base)
            ncol = ws.cell(4, base, 'Number sat'); paint(ncol, 'DDEAEF', NAVY, True)
            ws.merge_cells(start_row=4, start_column=base+1, end_row=4, end_column=base+9)
            parent = ws.cell(4, base+1, 'Cumulative grade share (%)')
            paint(parent, 'DAEEEE' if year == 2025 else 'EBE4F7', NAVY, True)
            for j, label in enumerate(GRADES, 1):
                cell = ws.cell(5, base+j, label)
                paint(cell, 'E9F6F4' if year == 2025 else 'F1EAF9', NAVY, True)

        rr = 6
        for subject in subjects:
            start = rr
            for age in ages:
                values = list(records[(subject, age, sex, 2025)]) + list(records[(subject, age, sex, 2026)])
                ws.cell(rr, 2, age)
                for j, val in enumerate(values):
                    cell = ws.cell(rr, j + 3, val)
                    # Mirror the source workbook's *display* precision without
                    # changing its underlying 0-100 numeric percentages.
                    # In the synthetic Table 3, H:O use 0.0 and P (A*-U) uses General.
                    if j in (0, 10):
                        cell.number_format = '#,##0'
                    elif j in (9, 19):
                        cell.number_format = 'General'
                    else:
                        cell.number_format = '0.0'
                for col in range(2, 23):
                    paint(ws.cell(rr, col), 'FFFFFF' if rr % 2 == 0 else 'F4F8FA')
                ws.row_dimensions[rr].height = 25
                rr += 1
            ws.merge_cells(start_row=start, start_column=1, end_row=rr-1, end_column=1)
            first = ws.cell(start, 1, subject)
            paint(first, 'DFEBF0', NAVY, True)
            for col in range(1, 23):
                ws.cell(rr-1, col).border = Border(bottom=Side(style='thin', color='D0DDE5'))
        assert rr == 68
        ws.print_area = 'A1:V67'
    assert out.sheetnames == ['Female', 'Male']
    path = ROOT / 'gold_output.xlsx'
    out.save(path)
    print(f'Generated {path} (two sheets, original cumulative grades retained)')

if __name__ == '__main__':
    build()
