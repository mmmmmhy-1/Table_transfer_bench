"""Independent fixed-width validation, optionally against all four official CSVs."""
from pathlib import Path
import argparse
import csv
import hashlib
import json
import re
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as letter

HERE = Path(__file__).resolve().parent
META = json.loads((HERE/'metadata.json').read_text(encoding='utf-8'))
STATIONS = [('Atlantic', 'KBOS', '54'), ('Atlantic', 'KLGA', '51'),
            ('Pacific', 'KSFO', '56'), ('Pacific', 'KLAX', '53')]


def verify(folder):
    for name, digest in META['integration']['sha256'].items():
        assert hashlib.sha256((HERE/name).read_bytes()).hexdigest() == digest
    assert (HERE/'instruction_guided.txt').read_bytes().split(b'\n\n', 1)[1] == (HERE/'instruction.txt').read_bytes()
    source = load_workbook(HERE/'input.xlsx')['WND']
    gold = load_workbook(HERE/'gold_output.xlsx')['Wind peaks']
    assert (source.max_row, source.max_column, source['A1'].value) == (34, 17, 'UTC date')
    assert (gold.max_row, gold.max_column) == (19, 19)
    assert set(map(str, source.merged_cells.ranges)) == set('A1:A3 B1:I1 J1:Q1 B2:E2 F2:I2 J2:M2 N2:Q2'.split())
    assert set(map(str, gold.merged_cells.ranges)) == set(
        'A1:A3 B1:B3 C1:C3 A4:A11 A12:A19 B4:B7 B8:B11 B12:B15 B16:B19 '
        'D1:G1 H1:K1 L1:O1 P1:S1 D2:D3 H2:H3 L2:L3 P2:P3 E2:G2 I2:K2 M2:O2 Q2:S2'.split())
    head = dict(A1='Coast', B1='Airport', C1='Sector')
    for t, hour in enumerate(range(0, 24, 6)):
        start = 4 + 4*t
        head[letter(start)+'1'] = f'{hour:02} UTC'
        head[letter(start)+'2'] = 'Reports'
        head[letter(start+1)+'2'] = 'Peak'
        for j, title in enumerate(['Day', 'From (°)', 'm/s'], 1):
            head[letter(start+j)+'3'] = title
    for row in gold.iter_rows(max_row=3):
        for cell in row:
            assert cell.value == head.get(cell.coordinate)
    included = 0
    for k, (coast, airport, minute) in enumerate(STATIONS):
        lookup = {}
        if folder:
            item = META['source']['captures'][airport]
            path = folder/(item['station']+'.csv')
            assert hashlib.sha256(path.read_bytes()).hexdigest() == item['sha256']
            with path.open(encoding='utf-8-sig', newline='') as stream:
                for rec in csv.DictReader(stream):
                    if rec['REPORT_TYPE'] == 'FM-15' and rec['DATE'][11:13] in ('00','06','12','18'):
                        assert rec['STATION'] == item['station'] and rec['CALL_SIGN'].strip() == airport
                        assert rec['DATE'] not in lookup
                        lookup[rec['DATE']] = rec['WND']
            assert len(lookup) == 124
        assert source.cell(1, 2+8*(k//2)).value == coast
        assert source.cell(2, 2+4*k).value == airport
        for si, sector in enumerate(('North','East','South','West')):
            r = 4+4*k+si
            assert [gold.cell(r,j).value for j in (1,2,3)] == [
                coast if r in (4,12) else None, airport if si == 0 else None, sector]
        for t, hour in enumerate(range(0,24,6)):
            c = 2+4*k+t
            assert source.cell(3,c).value == f'{hour:02}:{minute}'
            counts = [0]*4
            peaks = [None]*4
            for day in range(1,32):
                date = f'2023-01-{day:02}'
                assert source.cell(day+3,1).value == date
                token = source.cell(day+3,c).value
                if folder:
                    assert token == lookup[f'{date}T{hour:02}:{minute}:00']
                match = re.fullmatch('([0-9]{3}),5,N,([0-9]{4}),5', token)
                if not match:
                    continue
                angle, rate = map(int, match.groups())
                assert 1 <= angle <= 360 and rate < 9999
                i = ((angle+45)//90)%4
                included += 1
                counts[i] += 1
                if peaks[i] is None or rate > peaks[i][0]:
                    peaks[i] = rate, day, angle
            for i, (rate, day, angle) in enumerate(peaks):
                for j, value in enumerate([counts[i], day, angle, rate/10]):
                    x = gold.cell(4+4*k+i, 4+4*t+j)
                    assert type(x.value) in (float,int) and x.value == value, x.coordinate
    assert included == 439
    print('496 WND fields, 439 eligible, 361 Gold cells, 28 merges OK. CSV check:', bool(folder))


def regression():
    from evaluate import evaluate
    tests = [('G4','=82/10',1), ('G4',"='Wind peaks'!K4",1), ('G4','=82/10 # note',0),
             ('G4','=1/0',0), ('G4',82,0), ('P11',16,0), ('I4',16,0), ('F4',0,0),
             ('D4',7,0), ('R11',None,0), ('D4','10',0), ('merge',None,0),
             ('shift',None,1), ('hidden',None,0), ('swap',None,0)]
    with TemporaryDirectory() as tmp:
        out = Path(tmp)/'submission.xlsx'
        assert evaluate(HERE/'gold_output.xlsx')['hard_task_success']
        assert not evaluate(HERE/'input.xlsx')['hard_task_success']
        for key, value, expected in tests:
            b = load_workbook(HERE/'gold_output.xlsx')
            w = b.active
            if key == 'merge':
                w.unmerge_cells('B4:B7')
            elif key == 'hidden':
                w.row_dimensions[11].hidden = True
            elif key == 'shift':
                areas = list(w.merged_cells.ranges)
                for a in areas:
                    w.unmerge_cells(str(a))
                w.move_range('A1:S19', rows=2, cols=1)
                for a in areas:
                    a.shift(col_shift=1, row_shift=2)
                    w.merge_cells(str(a))
            elif key == 'swap':
                for r in range(4,20):
                    for j in range(4,8):
                        x,y = w.cell(r,j),w.cell(r,j+4)
                        x.value,y.value = y.value,x.value
            else:
                w[key] = value
            b.save(out)
            result = evaluate(out)
            assert result['hard_task_success'] == expected, (key, result)
    print('17 scorer checks OK')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--official', type=Path)
    parser.add_argument('--check-evaluator', action='store_true')
    args = parser.parse_args()
    verify(args.official)
    if args.check_evaluator:
        regression()
