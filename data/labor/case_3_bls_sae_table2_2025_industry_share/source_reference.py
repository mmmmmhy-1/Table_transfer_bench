"""Single-sheet independent evaluator, based on shuffled BLS Table 2 Input.
Run python evaluate.py submission.xlsx [input.xlsx]. Does NOT load Gold.
"""
from __future__ import annotations
import sys,re,math,ast,json,collections,zipfile,xml.etree.ElementTree as ET
from pathlib import Path

TARGET='Industry Share'
HERE=Path(__file__).resolve().parent

NS = {'x': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
CELL = '{' + NS['x'] + '}'
DASHES = {'–', '-', '—', '−'}


def col_num(s):
    n=0
    for x in s:
        n=n*26+ord(x.upper())-64
    return n

def col_letters(n):
    out=''
    while n:
        n,rem=divmod(n-1,26);out=chr(rem+65)+out
    return out

class XLSX:
    def __init__(self, path, sheet_index=1):
        self.path=Path(path)
        self.rows=collections.defaultdict(dict)
        self.merges=set()
        self.formulas={}
        with zipfile.ZipFile(path) as z:
            sst=[]
            if 'xl/sharedStrings.xml' in z.namelist():
                root=ET.fromstring(z.read('xl/sharedStrings.xml'))
                sst=[''.join(t.text or '' for t in si.findall('.//x:t',NS)) for si in root.findall('x:si',NS)]
            styles=ET.fromstring(z.read('xl/styles.xml'))
            xfs=styles.find('x:cellXfs',NS)
            self.indents=[]
            for xf in xfs.findall('x:xf',NS):
                al=xf.find('x:alignment',NS)
                self.indents.append(int(float(al.get('indent','0'))) if al is not None else 0)
            self.cells={}
            root=ET.fromstring(z.read(f'xl/worksheets/sheet{sheet_index}.xml'))
            for row in root.findall('.//x:sheetData/x:row',NS):
                r=int(row.get('r'))
                for c in row.findall('x:c',NS):
                    addr=c.get('r');letters=re.match(r'[A-Z]+',addr).group(0);j=col_num(letters)
                    v=c.find('x:v',NS);t=c.get('t');inline=c.find('x:is',NS)
                    raw=v.text if v is not None else None
                    if t=='s' and raw is not None: val=sst[int(raw)]
                    elif t in ('inlineStr','str') and inline is not None:val=''.join(q.text or '' for q in inline.findall('.//x:t',NS))
                    elif t in ('str','e') and raw is not None:val=raw
                    elif t=='b' and raw is not None:val=(raw=='1')
                    elif raw is None:val=None
                    else:
                        try:val=float(raw)
                        except (TypeError,ValueError):val=raw
                    formula=c.find('x:f',NS)
                    if formula is not None:self.formulas[addr]=formula.text or ''
                    sty=int(c.get('s','0'))
                    self.cells[addr]={'value':val,'style':sty,'indent':self.indents[sty] if sty<len(self.indents) else 0,'type':t}
                    if val is not None:self.rows[r][j]=val
            self.merges={x.get('ref') for x in root.findall('.//x:mergeCell',NS)}
            wb=ET.fromstring(z.read('xl/workbook.xml'))
            self.sheets=[(sh.get('name'),sh.get('state','visible')) for sh in wb.findall('.//x:sheet',NS)]
    def get(self,r,c):
        return self.rows.get(r,{}).get(c)
    def style(self,r,c):
        return self.cells.get(f'{col_letters(c)}{r}',{})

FOOTNOTE = re.compile(r'(?:\s*\(\d+\))+$')
def no_footnotes(s):return FOOTNOTE.sub('',str(s)).strip()

def source_table(path):
    doc=XLSX(path)
    headings=[r for r in sorted(doc.rows) if doc.get(r,1)=='State, area, and division']
    if len(headings)!=6:raise ValueError(f'Expected 6 published-sector blocks, found {headings}')
    all_blocks=[];canonical_geo=None;fact={};level_labels={};all_industries=[]
    for block,h in enumerate(headings):
        groups=[]
        for first in (2,5):
            industry=doc.get(h,first)
            if isinstance(industry,str) and industry.strip() and industry not in ('0',):
                y={}
                for col in range(first,first+3):
                    raw=doc.get(h+1,col)
                    if raw is None:raise ValueError(f'Missing year header {h+1} column {col}')
                    yr=int(float(raw))
                    if yr in y:raise ValueError(f'Duplicate year {yr} in block {block}')
                    y[yr]=col
                if set(y)!={2023,2024,2025}:raise ValueError(f'Unexpected years in block {block}: {y}')
                groups.append({'industry':industry.strip(),'years':y,'start_col':first})
        if not groups:raise ValueError(f'Empty industry block at {h}')
        all_industries += [g['industry'] for g in groups]
        block_geo=[];state='';metro=''
        for r in range(h+3, (headings[block+1] if block<5 else max(doc.rows)+1)):
            label=doc.get(r,1)
            if not isinstance(label,str) or not label.strip():continue
            if label.startswith(('Footnotes:', 'NOTE:', '(')) or label=='0':continue
            indent=doc.style(r,1).get('indent',0)
            # artifact_tool may drop custom Excel indent on export; controlled Input
            # therefore uses explicit nonbreaking-space hierarchy markers.
            prefix=len(label)-len(label.lstrip('\u00a0'))
            if prefix:indent=prefix//3
            if indent not in (0,1,2):continue
            # A geographical row must include an employment figure (many rows have a dash in mining only).
            if not any(doc.get(r,c) is not None for g in groups for c in range(g['start_col'],g['start_col']+3)):
                continue
            clean=no_footnotes(label)
            if indent==0:state=clean;metro='';key=('state',state)
            elif indent==1:
                if not state:raise ValueError(f'Metro without state at {r}')
                metro=clean;key=('metro',state,metro)
            else:
                if not (state and metro):raise ValueError(f'Division without parent at {r}')
                key=('division',state,metro,clean)
            block_geo.append(key)
            if block==0:level_labels[key]=label
            for group in groups:
                for yr, col in group['years'].items():
                    value=doc.get(r,col)
                    if value is not None and not isinstance(value,(int,float,str)):
                        raise ValueError(f'Unexpected cell {r}/{col}: {value!r}')
                    fk=(key,yr,group['industry'])
                    if fk in fact:raise ValueError(f'Duplicate input fact: {fk}')
                    if isinstance(value,str) and value.strip() in DASHES:value='–'
                    fact[fk]=value
        if canonical_geo is None:canonical_geo=block_geo
        elif canonical_geo!=block_geo:
            raise ValueError(f'Geographic hierarchy differs in block {block}: {len(canonical_geo)} vs {len(block_geo)}')
        all_blocks.append({'header_row':h,'groups':groups, 'geo_count':len(block_geo)})
    if 'Total' in all_industries:raise ValueError('Input leaks the source Total columns')
    if len(set(all_industries))!=11:raise ValueError(f'Expected 11 unique sectors, got {all_industries}')
    division_keys=[x for x in canonical_geo if x[0]=='division']
    if len(division_keys)!=37:raise ValueError(f'Expected 37 source divisions, found {len(division_keys)}')
    missing=[]
    for key in division_keys:
        for yr in (2023,2024,2025):
            for industry in all_industries:
                v=fact[(key,yr,industry)]
                if v is None or isinstance(v,str):missing.append((key,yr,industry,v))
    if any(x[2]!='Mining and Logging' for x in missing):
        raise ValueError(f'Unexpected missing outside Mining: {[x for x in missing if x[2]!="Mining and Logging"][:8]}')
    records=[]
    for key in sorted(division_keys, key=lambda z: (z[3].casefold(),z[1].casefold(),z[2].casefold())):
        state,metro,division=key[1:]
        rawlabel=level_labels[key]
        for year in (2023,2024,2025):
            values={industry:fact[(key,year,industry)] for industry in all_industries}
            missing_mining=values['Mining and Logging'] is None or isinstance(values['Mining and Logging'],str)
            if not missing_mining:status='COMPLETE'
            elif '(2)' in rawlabel:status='COMBINED'  # Source BLOCK 1 footnote (2): mining combined with construction.
            elif '(5)' in rawlabel:status='UNAVAILABLE'
            else:raise ValueError(f'Mining missing but neither (2) nor (5) source footnote: {rawlabel}')
            if status=='UNAVAILABLE':quality='PARTIAL'
            elif status=='COMBINED':quality='COMBINED'
            else:quality='COMPLETE'
            source_sum=sum(float(v) for v in values.values() if isinstance(v,(float,int)))
            records.append({'state_section':state,'parent_metro':metro,'area':division,'year':year,'values':values,
               'coverage':quality,'published_sector_sum':source_sum, 'input_area_label':rawlabel})
    return {'doc':doc,'blocks':all_blocks,'geo_keys':canonical_geo,'industries':all_industries,
            'records':records,'missing_count':len(missing),'source_facts':fact,'division_count':len(division_keys),
            'metro_count':sum(x[0]=='metro' for x in canonical_geo),'state_count':sum(x[0]=='state' for x in canonical_geo)}
