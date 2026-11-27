#!/usr/bin/env python3
"""Independent, deterministic evaluator for EIA USA 2024 Case 2.

USAGE: python evaluate.py path/to/submission.xlsx
- Reads only this case's published `input.xlsx` (never gold_output.xlsx).
- Accepts equivalent numeric values or supported same-sheet arithmetic formulas.
- Validates semantic 2-tier headers and actual merges, source coverage, numeric
  precision, percentage types/formats, source attribution and year order.
- Formula expression and cache, if present, must agree. No arbitrary code runs.
"""
from __future__ import annotations

import ast
import json
import math
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

BASE = Path(__file__).resolve().parent
SECTORS = ('Residential', 'Commercial', 'Industrial', 'Other', 'Transportation', 'Total')
PART_SECTORS = SECTORS[:-1]
CATEGORIES = list(PART_SECTORS) * 2 + list(SECTORS) + list(PART_SECTORS) + list(SECTORS)
HEADERS = ('Sales Share (%)', 'Customer Share (%)', 'Usage per Customer (MWh/customer)', 'Usage Index (US=100)', 'YoY Usage Growth (%)')
XNS = {'x': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
PKG = '{http://schemas.openxmlformats.org/package/2006/relationships}'
OFFICE = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def col_letters(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def read_xlsx(path):
    with zipfile.ZipFile(path) as z:
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            strings = [''.join(t.itertext()) for t in root.findall('x:si', XNS)]
        book = ET.fromstring(z.read('xl/workbook.xml'))
        sheets = book.findall('.//x:sheets/x:sheet', XNS)
        rel_root = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rels = {el.get('Id'): el.get('Target') for el in rel_root}
        outputs = []
        for sh in sheets:
            tgt = rels[sh.get(OFFICE + 'id')]
            name = tgt.lstrip('/') if tgt.startswith('/') else 'xl/' + tgt
            name = name.replace('xl/xl/', 'xl/')
            xml = ET.fromstring(z.read(name))
            cells = {}
            for cell in xml.findall('.//x:sheetData/x:row/x:c', XNS):
                v = cell.find('x:v', XNS)
                f = cell.find('x:f', XNS)
                inline = cell.find('x:is', XNS)
                raw = v.text if v is not None else (''.join(inline.itertext()) if inline is not None else None)
                if raw is not None:
                    typ = cell.get('t')
                    if typ == 's':
                        raw = strings[int(raw)]
                    elif typ not in ('e', 'str', 'inlineStr', 'b'):
                        try:
                            raw = float(raw)
                            if raw.is_integer(): raw = int(raw)
                        except (ValueError, TypeError):
                            pass
                cells[cell.get('r')] = {'v': raw, 'f': f.text if f is not None else None, 'style': int(cell.get('s', 0))}
            merges = {m.get('ref') for m in xml.findall('.//x:mergeCell', XNS)}
            outputs.append({'name': sh.get('name'), 'cells': cells, 'merges': merges})
        st = ET.fromstring(z.read('xl/styles.xml')) if 'xl/styles.xml' in z.namelist() else None
        formats = {}
        xf = []
        if st is not None:
            fmts = st.find('x:numFmts', XNS)
            if fmts is not None:
                formats = {int(x.get('numFmtId')): x.get('formatCode', '') for x in fmts}
            allxf = st.find('x:cellXfs', XNS)
            if allxf is not None:
                xf = [int(x.get('numFmtId', '0')) for x in allxf]
        return outputs, formats, xf


def val(sh, ref):
    c = sh['cells'].get(ref)
    return c.get('v') if c else None


def norm(s):
    return re.sub(r'\s+', ' ', str(s or '').strip()).casefold()


def load_source(path):
    sheets, _, _ = read_xlsx(path)
    if len(sheets) != 1:
        raise ValueError('Input must be a one-sheet Table 8 workbook')
    sh = sheets[0]
    if not norm(val(sh, 'A1')).startswith('table 8.'):
        raise ValueError('Input is not the authentic EIA Table 8 adaptation')
    hr = next((r for r in range(1, 20) if norm(val(sh, f'A{r}')) == 'sector'), None)
    if hr is None:
        raise ValueError('Source year header not found')
    years = {}
    for j in range(2, 60):
        raw = val(sh, f'{col_letters(j)}{hr}')
        m = re.search(r'year\s*(\d{4})', str(raw or ''), re.I)
        if m:
            y = int(m.group(1))
            if y in years:
                raise ValueError(f'Duplicate source year {y}')
            years[y] = col_letters(j)
    if sorted(years) != list(range(1990, 2025)):
        raise ValueError('Input year span incomplete')
    start = {}
    for r in range(hr + 1, 45):
        label = norm(val(sh, f'A{r}'))
        if label.startswith('sales (megawatt'):
            start['Sales'] = r
        elif label.startswith('revenue (thousand'):
            start['Revenue'] = r
        elif label == 'customers':
            start['Customers'] = r
    if set(start) != {'Sales', 'Revenue', 'Customers'}:
        raise ValueError('Required source blocks missing')
    source = {}
    for metric in start:
        source[metric] = {}
        for i, sector in enumerate(SECTORS, 1):
            r = start[metric] + i
            if norm(val(sh, f'A{r}')) != sector.casefold():
                raise ValueError(f'Source row mismatch: {metric}/{sector}')
            for y, letter in years.items():
                v = val(sh, f'{letter}{r}')
                if v == 'NA': v = None
                elif not isinstance(v, (int, float)) or v < 0:
                    raise ValueError(f'Bad source numeric value {metric}/{sector}/{y}: {v}')
                source[metric][(y, sector)] = v
    return source


def formula_value(sh, ref, visited=None):
    """Safely interpret arithmetic and a small documented whitelist of Excel functions.

    The evaluator never executes arbitrary functions, Python code or external links.
    Missing caches are permitted; present caches must agree with the formula.
    """
    from decimal import Decimal, ROUND_HALF_UP

    if visited is None:
        visited = frozenset()
    if ref in visited:
        raise ValueError(f'Circular formula at {ref}')
    cell = sh['cells'].get(ref)
    if cell is None:
        return None
    raw_formula = cell['f']
    if raw_formula is None:
        return cell['v']
    f = raw_formula.lstrip('=').replace('$', '').replace('^', '**')
    # Strip ONLY this exact sheet's qualifier, not arbitrary external references.
    for name in ("'Consumption Profile'!", 'Consumption Profile!'):
        f = f.replace(name, '')
    # Expand a bounded same-worksheet range for safe SUM(B7:F7) style use.
    def expand_range(m):
        def col_index(letters):
            n=0
            for ch in letters: n=n*26+ord(ch)-64
            return n
        c1,r1,c2,r2=col_index(m.group(1)),int(m.group(2)),col_index(m.group(3)),int(m.group(4))
        if c1>c2 or r1>r2 or (c2-c1+1)*(r2-r1+1)>210:
            raise ValueError('Unsupported or oversized SUM range')
        return ','.join(f'{col_letters(c)}{r}' for r in range(r1,r2+1) for c in range(c1,c2+1))
    f=re.sub(r'(?<![A-Za-z0-9_])([A-Z]{1,3})([1-9][0-9]*):([A-Z]{1,3})([1-9][0-9]*)(?![A-Za-z0-9_])',expand_range,f)
    tree = ast.parse(f, mode='eval')
    # Validate every branch before interpreting, even branches IF/IFERROR skip.
    def syntax_guard(node):
        if isinstance(node,ast.Expression): return syntax_guard(node.body)
        if isinstance(node,ast.Constant) and isinstance(node.value,(float,int,str,bool)): return
        if isinstance(node,ast.Name) and re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]*',node.id.upper()): return
        if isinstance(node,ast.UnaryOp) and isinstance(node.op,(ast.UAdd,ast.USub)):
            syntax_guard(node.operand); return
        if isinstance(node,ast.BinOp) and isinstance(node.op,(ast.Add,ast.Sub,ast.Mult,ast.Div,ast.Pow)):
            syntax_guard(node.left);syntax_guard(node.right);return
        if isinstance(node,ast.Compare) and len(node.ops)==1 and isinstance(node.ops[0],(ast.Eq,ast.NotEq,ast.Lt,ast.Gt,ast.LtE,ast.GtE)):
            syntax_guard(node.left);syntax_guard(node.comparators[0]);return
        if isinstance(node,ast.Call) and isinstance(node.func,ast.Name) and not node.keywords:
            name=node.func.id.upper()
            sizes={'IF':(3,3),'IFERROR':(2,2),'ROUND':(2,2),'SUM':(1,210)}
            if name in sizes and sizes[name][0]<=len(node.args)<=sizes[name][1]:
                for arg in node.args:syntax_guard(arg)
                return
        raise ValueError(f'Unsupported/untrusted syntax: {type(node).__name__}')
    syntax_guard(tree)
    visited = visited | {ref}

    def ev(node):
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (float, int, str, bool)):
            return node.value
        if isinstance(node, ast.UnaryOp):
            v = ev(node.operand)
            if not isinstance(v, (int,float)) or isinstance(v,bool):
                raise ValueError('Unary numeric operator references nonnumber')
            if isinstance(node.op, ast.UAdd): return +v
            if isinstance(node.op, ast.USub): return -v
        if isinstance(node, ast.BinOp):
            a,b = ev(node.left),ev(node.right)
            if not all(isinstance(x,(int,float)) and not isinstance(x,bool) for x in (a,b)):
                raise ValueError('Arithmetic formula references nonnumeric cell')
            if isinstance(node.op, ast.Add): return a+b
            if isinstance(node.op, ast.Sub): return a-b
            if isinstance(node.op, ast.Mult): return a*b
            if isinstance(node.op, ast.Div): return a/b
            if isinstance(node.op, ast.Pow):
                if abs(b)>100: raise ValueError('Exponent outside safe range')
                return a**b
        if isinstance(node, ast.Compare) and len(node.ops)==1:
            a,b=ev(node.left),ev(node.comparators[0])
            op=node.ops[0]
            if isinstance(op,ast.Eq): return a==b
            if isinstance(op,ast.NotEq): return a!=b
            if not isinstance(a,(int,float)) or not isinstance(b,(int,float)):
                raise ValueError('Comparison requires numeric values')
            if isinstance(op,ast.Gt): return a>b
            if isinstance(op,ast.Lt): return a<b
            if isinstance(op,ast.GtE): return a>=b
            if isinstance(op,ast.LtE): return a<=b
        if isinstance(node, ast.Name) and re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]*',node.id.upper()):
            return formula_value(sh,node.id.upper(),visited)
        if isinstance(node, ast.Call) and isinstance(node.func,ast.Name) and not node.keywords:
            name=node.func.id.upper()
            if name=='IF' and len(node.args)==3:
                return ev(node.args[1]) if bool(ev(node.args[0])) else ev(node.args[2])
            if name=='IFERROR' and len(node.args)==2:
                try:
                    return ev(node.args[0])
                except (ArithmeticError, ValueError, OverflowError):
                    return ev(node.args[1])
            if name=='SUM' and len(node.args)>=1:
                values=[ev(a) for a in node.args]
                if any(not isinstance(v,(float,int)) or isinstance(v,bool) for v in values):
                    raise ValueError('SUM must reference numeric inputs only')
                return sum(values)
            if name=='ROUND' and len(node.args)==2:
                value,digits=ev(node.args[0]),ev(node.args[1])
                if not isinstance(value,(int,float)) or not isinstance(digits,(int,float)) or int(digits)!=digits or not -15<=digits<=15:
                    raise ValueError('Unsafe ROUND arguments')
                quant=Decimal('1').scaleb(-int(digits))
                return float(Decimal(str(value)).quantize(quant,rounding=ROUND_HALF_UP))
        raise ValueError(f'Unsupported/untrusted formula construct: {type(node).__name__}')

    result=ev(tree)
    if not isinstance(result,(int,float)) or isinstance(result,bool) or not math.isfinite(result):
        raise ValueError(f'Bad computed formula at {ref}')
    cache=cell['v']
    if isinstance(cache,(int,float)) and not isinstance(cache,bool) and not math.isclose(result,cache,rel_tol=1e-9,abs_tol=1e-12):
        raise ValueError(f'Stale/inconsistent cached formula at {ref}: formula={result}, cache={cache}')
    return result


def format_for_cell(sh, ref, formats, xfs):
    cell = sh['cells'].get(ref)
    if cell is None: return ''
    ix = cell['style']
    nfid = xfs[ix] if 0 <= ix < len(xfs) else 0
    builtin = {2: '0.00', 10: '0.00%', 9: '0%'}
    return formats.get(nfid, builtin.get(nfid, ''))


def good_format(fmt, kind):
    # Numeric sections must preserve the exact requested precision. Accept
    # standard Excel negative-number parentheses, optional colors and text @.
    # A numeric pattern's displayed precision is distinct from stored precision.
    if not fmt or len(fmt.split(';')) > 4:
        return False
    sections = fmt.split(';')
    patterns = {
        'sales_share': r'0\.00\s*%',
        'customer_share': r'0\.00000\s*%',
        'usage': r'(?:#,##)?0\.00',
        'index': r'(?:#,##)?0\.0',
        'yoy_growth': r'0\.00\s*%',
    }
    for i, segment in enumerate(sections):
        segment = re.sub(r'\[[^\]]+\]', '', segment).strip()
        if segment == '@' and i == 3 and len(sections) == 4:
            continue  # only the FOURTH Excel format section formats text
        # 1-3 numeric sections format positive, negative, and zero values;
        # a third-section @ would hide/misformat zero, not format text.
        if segment.startswith('(') and segment.endswith(')'):
            segment = segment[1:-1].strip()  # e.g. 0.00%;(0.00%)
        segment = segment.lstrip('+-')
        if not re.fullmatch(patterns[kind], segment):
            return False
    return True


def check_numeric(sh, ref, expected, kind, count, formats, xfs):
    errors=[]
    c=sh['cells'].get(ref)
    if expected is None:
        count['missing']+=1
        if c is not None and (c['v'] is not None or c['f'] is not None):
            errors.append(f'{ref}: non-applicable field must be a genuinely blank cell, not {c["v"]!r}')
        return errors
    count[kind]+=1
    try:
        actual=formula_value(sh,ref)
    except Exception as exc:
        return [f'{ref}: invalid or unsafe formula: {str(exc)[:120]}']
    if not isinstance(actual,(int,float)) or isinstance(actual,bool) or not math.isfinite(actual):
        return [f'{ref}: expected numeric {expected:.12g}, got {actual!r}']
    # Strictly RELATIVE comparison for tiny sector share fractions: no hidden
    # 1e-8 absolute allowance causing 1-2% mistakes to pass.
    abs_tol=0 if kind in ('sales_share','customer_share') else 1e-12
    if not math.isclose(actual,expected,rel_tol=1e-9,abs_tol=abs_tol):
        errors.append(f'{ref}: expected {expected:.15g}, got {actual:.15g}')
    fmt=format_for_cell(sh,ref,formats,xfs)
    if not good_format(fmt,kind):
        errors.append(f'{ref}: {kind} number format has wrong decimals/type: {fmt!r}')
    return errors


def validate(submission):
    errors=[]
    source=load_source(BASE/'input.xlsx')
    sheets,formats,xfs=read_xlsx(Path(submission))
    if len(sheets)!=1 or sheets[0]['name']!='Consumption Profile':
        return {'passed':False,'errors':['Exactly one worksheet named Consumption Profile is required']}
    sh=sheets[0]
    # A decorative note can legitimately contain the word "Year". Identify
    # the semantic header by its merged shape and group labels instead.
    def looks_like_header(row):
        return (f'A{row}:A{row+1}' in sh['merges']
                and norm(val(sh, f'B{row+1}')) == 'residential'
                and all(norm(val(sh, f'{col_letters(c)}{row}')) == norm(label)
                        for c, label in zip((2, 7, 12, 18, 23), HEADERS)))

    candidates=sorted(int(m.group(1)) for ref,c in sh['cells'].items()
                      if (m:=re.fullmatch(r'A([1-9][0-9]*)',ref))
                      and norm(c['v'])=='year'
                      and looks_like_header(int(m.group(1))))
    if len(candidates)!=1:
        return {'passed':False,'errors':[f'Expected one valid two-level header with Year and Residential; found {len(candidates)}']}
    header=candidates[0]
    groups=[(2,6,HEADERS[0]),(7,11,HEADERS[1]),(12,17,HEADERS[2]),
            (18,22,HEADERS[3]),(23,28,HEADERS[4])]
    mandatory_merges={f'A{header}:A{header+1}'}
    for start,end,label in groups:
        mandatory_merges.add(f'{col_letters(start)}{header}:{col_letters(end)}{header}')
        if norm(val(sh,f'{col_letters(start)}{header}'))!=norm(label):
            errors.append(f'Wrong group name {col_letters(start)}{header}; expected {label!r}')
    for merge in sorted(mandatory_merges):
        if merge not in sh['merges']:
            errors.append(f'Missing semantic header merge {merge}')
    for col,sector in enumerate(CATEGORIES,2):
        ref=f'{col_letters(col)}{header+1}'
        if norm(val(sh,ref))!=norm(sector):
            errors.append(f'{ref}: wrong child category, expected {sector}')

    totals={}
    usage={}
    for year in range(1990,2025):
        usage[year]={}
        for s in PART_SECTORS:
            sal=source['Sales'][(year,s)]
            cus=source['Customers'][(year,s)]
            if (sal is None)!=(cus is None):
                errors.append(f'{year}/{s}: inconsistent source Sales and Customers applicability')
            if cus is not None and cus<=0:
                errors.append(f'{year}/{s}: nonpositive source customer denominator')
            usage[year][s]=sal/cus if sal is not None and cus is not None and cus>0 else None
        tot_sales=sum(source['Sales'][(year,s)] for s in PART_SECTORS if source['Sales'][(year,s)] is not None)
        tot_customers=sum(source['Customers'][(year,s)] for s in PART_SECTORS if source['Customers'][(year,s)] is not None)
        if tot_sales<=0 or tot_customers<=0:
            errors.append(f'{year}: invalid recalculated national denominators')
            continue
        totals[year]=(tot_sales,tot_customers)
        usage[year]['Total']=tot_sales/tot_customers

    count={k:0 for k in ('sales_share','customer_share','usage','index','yoy_growth','missing')}
    for year in range(1990,2025):
        row=header+2+year-1990
        got_year=val(sh,f'A{row}')
        if got_year!=year or isinstance(got_year,bool):
            errors.append(f'A{row}: expected numeric Year {year}, got {got_year!r}')
        if year not in totals:
            continue
        tot_sales,tot_customers=totals[year]
        for j,sector in enumerate(PART_SECTORS,2):
            sal=source['Sales'][(year,sector)]
            expected=sal/tot_sales if sal is not None else None
            errors+=check_numeric(sh,f'{col_letters(j)}{row}',expected,'sales_share',count,formats,xfs)
        for j,sector in enumerate(PART_SECTORS,7):
            cus=source['Customers'][(year,sector)]
            expected=cus/tot_customers if cus is not None else None
            errors+=check_numeric(sh,f'{col_letters(j)}{row}',expected,'customer_share',count,formats,xfs)
        for j,sector in enumerate(SECTORS,12):
            errors+=check_numeric(sh,f'{col_letters(j)}{row}',usage[year][sector],'usage',count,formats,xfs)
        for j,sector in enumerate(PART_SECTORS,18):
            v=usage[year][sector]
            expected=v/usage[year]['Total']*100 if v is not None else None
            errors+=check_numeric(sh,f'{col_letters(j)}{row}',expected,'index',count,formats,xfs)
        for j,sector in enumerate(SECTORS,23):
            current=usage[year][sector]
            previous=usage[year-1][sector] if year>1990 else None
            expected=(current/previous-1) if current is not None and previous is not None and previous!=0 else None
            errors+=check_numeric(sh,f'{col_letters(j)}{row}',expected,'yoy_growth',count,formats,xfs)

    # Scan the FULL populated range: do not ignore columns AH+ or distant years.
    data_start=header+2
    data_end=data_start+34
    note_cells=[]
    for ref,cell in sh['cells'].items():
        if cell['v'] is None and cell['f'] is None:
            continue  # styled but empty is allowed outside and inside the table
        m=re.fullmatch(r'([A-Z]+)([1-9][0-9]*)',ref)
        if not m:
            errors.append(f'Invalid cell coordinate {ref!r}')
            continue
        col=0
        for ch in m.group(1): col=26*col+ord(ch)-64
        r=int(m.group(2))
        if header<=r<=data_end and col>28:
            errors.append(f'Unexpected extra table column {ref}')
        elif r in (header,header+1) and col<=28:
            # Header value/merge checks above cover expected cells;
            # additional text in blank merged cells is not a valid header.
            allowed=(r==header and (col==1 or col in (2,7,12,18,23))) or (r==header+1 and 2<=col<=28)
            if not allowed:
                errors.append(f'Unexpected header content {ref}')
        elif r<data_start or r>data_end:
            if cell['f'] is not None:
                errors.append(f'Unexpected formula outside 1990-2024 table: {ref}')
            elif isinstance(cell['v'],(int,float)):
                # A numeric year can be part of a decorative pre-table title.
                # Below the table, standalone numbers resemble extra data rows.
                if not (r < header and col <= 28):
                    errors.append(f'Unexpected numeric outside 1990-2024 table: {ref}')
            elif r!=header and r!=header+1 and isinstance(cell['v'],str):
                note_cells.append((r,cell['v']))
    # An explicit attribution is required, not just the string "EIA" in a
    # title, a standalone label, or a negative/disclaimer sentence. The note
    # can appear below the table, just above the semantic header, or anywhere
    # outside the table when it clearly labels an attribution ("Source:",
    # "Data from", "Based on" etc.). The agency's full name without the
    # Source: prefix is allowed when identifying its Table/Profile.
    agency = re.compile(r'\bEIA\b|\bEnergy\s+Information\s+Administration\b|\beia\.gov\b',re.I)
    explicit_source = re.compile(
        r'\b(?:source|citation|reference|attribution)\s*[:\-\u2014]'
        r'|\b(?:data\s+from|based\s+on|derived\s+from|adapted\s+from|'
        r'provided\s+by|published\s+by)\b', re.I)
    identifiable_source = re.compile(
        r'\b(?:Table\s*(?:No\.\s*)?\d+|Profile|State\s+Electricity|Statistics)\b'
        r'|\beia\.gov\b',re.I)
    source_disclaimer = re.compile(
        r'\b(?:not|never)\s+(?:\w+\s+){0,2}'
        r'(?:provided\s+by|published\s+by|from|based\s+on|derived\s+from|sourced\s+from)'
        r'\s+(?:the\s+)?(?:U\.S\.\s+)?(?:EIA|Energy\s+Information\s+Administration)\b'
        r'|\b(?:unrelated\s+to|not\s+affiliated\s+with|without|no)\s+'
        r'(?:the\s+)?(?:U\.S\.\s+)?(?:EIA|Energy\s+Information\s+Administration)\b',re.I)
    def valid_source_note(row,text):
        # Validate the attribution clause itself. A later independent note may
        # legitimately explain that an NA or a derived percentage was *not*
        # published by EIA; this does not negate an earlier positive source.
        # Equally, a negated "provided by EIA" phrase cannot by itself count
        # as the positive "provided by" source label.
        agencies = list(agency.finditer(text))
        if not agencies:
            return False
        for label in explicit_source.finditer(text):
            for mention in agencies:
                if mention.start() < label.end():
                    continue
                # Source label and attribution must be in the same short
                # attribution clause, not in a later unrelated discussion.
                between = text[label.end():mention.start()]
                if len(between) > 120 or re.search(r'[;.!?]\s', re.sub(r'\bU\.S\.', 'US', between, flags=re.I)):
                    continue
                candidate = text[max(0, label.start()-55):mention.end()]
                if source_disclaimer.search(candidate):
                    continue
                return True
        if row > data_end or row == header-1:
            for mention in agencies:
                # An identifiable source without a Source: label is valid in
                # the designated note zone, unless this *mention* is negated.
                snippet = text[max(0,mention.start()-65):mention.end()+65]
                if identifiable_source.search(snippet) and not source_disclaimer.search(text[max(0,mention.start()-65):mention.end()]):
                    return True
        return False
    if not any(valid_source_note(row,text) for row,text in note_cells):
        errors.append('Missing explicit EIA attribution note (source label or identifiable EIA Table/Profile reference) outside the table')
    return {'passed':not errors,'errors':errors[:50],'error_count':len(errors),
            'checked_years':35,
            'checked_derived_cells':sum(count[k] for k in ('sales_share','customer_share','usage','index','yoy_growth')),
            'checked_missing_cells':count['missing'],'numeric_by_metric':count,'header_row':header,
            'national_total_policy':'sum_applicable_sectors'}


def evaluate(candidate):
    try:
        result = validate(candidate)
    except Exception as error:
        return {'hard_task_success': 0, 'errors': [str(error) or type(error).__name__]}
    return {**result, 'hard_task_success': int(result['passed'])}


if __name__=='__main__':
    if len(sys.argv)!=2:
        print('usage: python evaluate.py path/to/submission.xlsx',file=sys.stderr)
        sys.exit(2)
    try:
        result=validate(sys.argv[1])
    except Exception as exc:
        result={'passed':False,'errors':[f'Cannot evaluate: {type(exc).__name__}: {exc}']}
    print(json.dumps(result,indent=2))
    sys.exit(0 if result['passed'] else 1)
