"""Path-aware scoring for the ONS subgroup comparison."""
from decimal import Decimal, ROUND_HALF_UP
from openpyxl.formula import Tokenizer
from fractions import Fraction
import json
import math
import operator
from pathlib import Path
import re
import sys

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple, column_index_from_string

HERE = Path(__file__).resolve().parent
SHEET = "Budget comparison"
TITLE = "UK household budget differences | FYE 2024"
PATHS = (
    ("Retired households", "State pension", "Two adults"),
    ("Retired households", "Other retired", "Two adults"),
    ("Retired and non-retired households", "Two adults", "One child"),
    ("Retired and non-retired households", "Two adults", "Two children"),
)
SUBGROUPS = ("Food", "Non-alcoholic drinks")
HEADER = {
    (1,0,3,0):"Subgroup", (1,1,3,1):"Item code", (1,2,3,2):"Item",
    (1,3,1,7):"Retired households | Two adults", (1,8,1,12):"Retired and non-retired households | Two adults",
    (2,3,2,4):"State pension", (2,5,2,6):"Other retired", (2,8,2,9):"One child", (2,10,2,11):"Two children",
    (2,7,3,7):"Other retired − State pension (pp)", (2,12,3,12):"Two children − One child (pp)",
}
ARITHMETIC = {"+": operator.add, "-": operator.sub,
              "*": operator.mul, "/": operator.truediv}
PRECEDENCE = {"+": 1, "-": 1, "*": 2, "/": 2}
REFERENCE = re.compile(
    r"(?:(?:'" + re.escape(SHEET) + r"')!)?(\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6})",
    re.IGNORECASE,
)


PERCENT_COLS = (4,6,9,11)
PP_COLS = (7,12)


def read_reference(input_path, fixed_columns=None, rounded_ranking=False):
    """Resolve complete merged paths and rank exact fractions, ignoring display precision."""
    w = load_workbook(input_path, data_only=True)["Household spending"]
    anchors = {}
    for m in w.merged_cells.ranges:
        if m.min_row > 5:
            continue
        label = w.cell(m.min_row,m.min_col).value
        for r in range(m.min_row,m.max_row+1):
            for c in range(m.min_col,m.max_col+1):
                anchors[r,c] = label
    resolved = {}
    for c in range(5,w.max_column+1):
        path = tuple(anchors.get((r,c),w.cell(r,c).value) for r in (3,4,5))
        if path in PATHS:
            if path in resolved:
                raise ValueError(f"Duplicate household path: {path}")
            resolved[path] = c
    cols = list(fixed_columns) if fixed_columns is not None else [resolved[path] for path in PATHS]
    groups = {g:[] for g in SUBGROUPS}
    totals = {}
    group = None
    for r in range(6,w.max_row+1):
        label = w.cell(r,2).value
        code = w.cell(r,3).value
        if label in groups:
            group = label
            totals[group] = [w.cell(r,c).value for c in cols]
            continue
        if not isinstance(code,str) or not re.fullmatch(r"1\.[12]\.\d+",code):
            continue
        expected_group = SUBGROUPS[int(code[2])-1]
        if expected_group != group or group not in totals:
            raise ValueError(f"Item {code} is outside its source group")
        amounts = [w.cell(r,c).value for c in cols]
        shares = [Fraction(str(a))/Fraction(str(d)) if type(a) in (int,float)
                  and type(d) in (int,float) and d>0 else None for a,d in zip(amounts,totals[group])]
        differences = [(shares[i+1]-shares[i])*100 if shares[i] is not None
                       and shares[i+1] is not None else None for i in (0,2)]
        groups[group].append((r,code,w.cell(r,4).value,amounts,shares,differences))
    top, output = {}, []
    for group, items in groups.items():
        ranking = []
        for j in range(2):
            eligible = [i for i in items if i[5][j] is not None]
            def magnitude(i):
                d = abs(i[5][j])
                return round(d,2) if rounded_ranking else d
            ranking.append(sorted(eligible,key=lambda i:(-magnitude(i),i[0]))[:3])
        top[group] = [[i[1] for i in selection] for selection in ranking]
        membership = {i[1] for selection in ranking for i in selection}
        for _,code,name,a,s,d in items:
            if code in membership:
                output.append((group,code,name,a[0],s[0],a[1],s[1],d[0],a[2],s[2],a[3],s[3],d[1]))
    return output,top,cols


def format_ok(code, value, point):
    # Keep Excel syntax distinct from display literals. A quoted sign is
    # visible, but a quoted percent character does not scale the number.
    parts = [[]]
    i = 0
    while i < len(code):
        ch = code[i]
        if ch == ";":
            parts.append([])
        elif ch == '"':
            end = code.find('"',i+1)
            if end < 0:
                return False
            parts[-1].extend(("literal", x) for x in code[i+1:end])
            i = end
        elif ch in ("\\","_"):
            symbol = ch
            i += 1
            if i >= len(code):
                return False
            parts[-1].append(("literal",code[i] if symbol=="\\" else " "))
        elif ch == "[":
            end = code.find("]",i+1)
            if end < 0 or not re.fullmatch(r"black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+",code[i+1:end],re.I):
                return False
            i = end
        else:
            parts[-1].append(("format",ch))
        i += 1
    if len(parts)>4 or not parts[0]:
        return False
    branch = 1 if value<0 and len(parts)>=2 else 2 if value==0 and len(parts)>=3 else 0
    tokens = parts[branch]
    if any(kind=="literal" and char not in "+-() pp" for kind,char in tokens):
        return False
    text = "".join(ch for _,ch in tokens).strip()
    unit = r"pp" if point else "%"
    match = re.fullmatch(r"([+\-(]?)\s*([#0,]*0|#+)\.00\s*"+unit+r"\s*(\)?)",text)
    if not match:
        return False
    sign, integer, close = match.groups()
    if not re.fullmatch(r"[#0]+(?:,[#0]{3})*",integer) or (sign=="(")!=(close==")"):
        return False
    if value>0:
        return sign=="+" if point else sign in ("","+")
    if value<0:
        # Excel supplies the minus sign itself for a single numeric section.
        return sign in ("-","(") if branch==1 else sign==""
    return sign in ("","+")


def candidate_value(sheet, cell, body, seen=frozenset()):
    if cell.data_type != "f":
        return cell.value
    if cell.coordinate in seen or len(seen) >= 32 or len(cell.value) > 300:
        raise ValueError(f"Invalid formula at {cell.coordinate}")
    visited = seen | {cell.coordinate}
    tokens = iter(token for token in Tokenizer(cell.value).items if token.type != "WHITE-SPACE")
    current = next(tokens, None)

    def consume(kind, subtype=None, literal=None):
        nonlocal current
        if (current is None or current.type != kind
                or (subtype is not None and current.subtype != subtype)
                or (literal is not None and current.value.upper() != literal)):
            return None
        token, current = current, next(tokens, None)
        return token

    def require(kind, subtype):
        if not consume(kind, subtype):
            raise ValueError(f"Invalid Excel formula at {cell.coordinate}")

    def atom():
        token = consume("OPERATOR-PREFIX")
        if token and token.value in ("+", "-"):
            value = atom()
            return value if token.value == "+" else -value
        if consume("PAREN", "OPEN"):
            value = expression()
            require("PAREN", "CLOSE")
            return value
        if consume("FUNC", "OPEN", "ROUND("):
            number = expression()
            require("SEP", "ARG")
            places = expression()
            require("FUNC", "CLOSE")
            if not places.is_finite() or not -15 <= places <= 15:
                raise ValueError(f"Unsupported ROUND precision at {cell.coordinate}")
            quantum = Decimal(1).scaleb(-int(places))
            return number.quantize(quantum, rounding=ROUND_HALF_UP)
        token = consume("OPERAND")
        if token and token.subtype == "NUMBER":
            return Decimal(token.value)
        if token and token.subtype == "RANGE":
            ref = REFERENCE.fullmatch(token.value)
            if ref:
                row, col = coordinate_to_tuple(ref[1].replace("$", "").upper())
                top, left, bottom, right = body
                if top <= row <= bottom and left + 3 <= col <= right:
                    value = candidate_value(sheet, sheet.cell(row, col), body, visited)
                    if type(value) in (int, float, Decimal):
                        return Decimal(str(value))
        raise ValueError(f"Unsupported same-sheet numeric formula at {cell.coordinate}")

    def expression(minimum=1):
        value = atom()
        while current is not None and current.type == "OPERATOR-INFIX":
            precedence = PRECEDENCE.get(current.value, 0)
            if precedence < minimum:
                break
            operation = consume("OPERATOR-INFIX").value
            value = ARITHMETIC[operation](value, expression(precedence + 1))
        return value

    value = expression()
    if current is not None:
        raise ValueError(f"Unexpected Excel token in formula at {cell.coordinate}")
    return value


def check_visibility(sheet, top, left, bottom, right):
    for row in range(top, bottom + 1):
        dim = sheet.row_dimensions.get(row)
        if (dim is None and sheet.sheet_format.zeroHeight) or (
                dim is not None and (dim.hidden or dim.height == 0)):
            raise ValueError(f"Hidden report row {row}")
    for dim in sheet.column_dimensions.values():
        first = dim.min or column_index_from_string(dim.index)
        if first <= right and (dim.max or first) >= left and (dim.hidden or dim.width == 0):
            raise ValueError(f"Hidden report column {dim.index}")


def evaluate(submission):
    errors = []
    def finish():
        return {"passed":not errors,"hard_task_success":int(not errors),"errors":errors[:30],"error_count":len(errors)}
    try:
        expected,_,_ = read_reference(HERE/"input.xlsx")
        book = load_workbook(submission,keep_links=False)
        if book.sheetnames != [SHEET] or book.active.sheet_state != "visible":
            errors.append(f"Expected one visible worksheet named {SHEET}")
            return finish()
        w = book.active
        # Only populated cells define the report extent; styling alone must not.
        filled = [x for x in w._cells.values() if x.value is not None]
        if len(filled)>20000:
            errors.append("Worksheet has too many populated cells")
            return finish()
        anchors = [x for x in filled if x.value==TITLE]
        if len(anchors)!=1:
            errors.append("Expected one report title")
            return finish()
        r,c = anchors[0].row,anchors[0].column
        last = r+3+len(expected)
        check_visibility(w, r, c, last, c+12)
        rel_merges = {(m.min_row-r,m.min_col-c,m.max_row-r,m.max_col-c)
                       for m in w.merged_cells.ranges if m.min_row!=m.max_row or m.min_col!=m.max_col}
        required = set(HEADER)
        for group in SUBGROUPS:
            indices = [i for i,row in enumerate(expected,4) if row[0]==group]
            if len(indices)>1:
                required.add((indices[0],0,indices[-1],0))
        if rel_merges-{(0,0,0,12)}!=required:
            errors.append("Incorrect semantic merge ranges")
        labels = {(i,j):v for (i,j,_,_),v in HEADER.items()}
        labels.update({(3,j):"£/week" if j in (3,5,8,10) else "Share (%)" for j in (3,4,5,6,8,9,10,11)})
        for i in range(1,4):
            for j in range(13):
                x=w.cell(r+i,c+j)
                if x.value!=labels.get((i,j)):
                    errors.append(f"{x.coordinate}: incorrect header")
        if any(not (r<=x.row<=last and c<=x.column<=c+12) or x.row==r and x.column!=c for x in filled):
            errors.append("Unexpected extra records or cells")
        if w.freeze_panes!=w.cell(r+4,c+3).coordinate:
            errors.append("Expected freeze pane below headers and after item fields")

        previous=None
        for i,row in enumerate(expected,4):
            for j,wanted in enumerate(row):
                x=w.cell(r+i,c+j)
                target=None if j==0 and wanted==previous else wanted
                number=type(target) in (int,float,Fraction)
                try:
                    actual=candidate_value(w, x, (r+4, c, last, c+12))
                    if number:
                        ok=type(actual) in (int,float,Decimal) and math.isclose(actual,float(target),rel_tol=0,abs_tol=1e-10)
                        if ok and j in (*PERCENT_COLS,*PP_COLS):
                            ok=format_ok(x.number_format,actual,j in PP_COLS)
                    else:
                        ok=type(actual) is type(target) and actual==target
                    if not ok:
                        errors.append(f"{x.coordinate}: expected {str(target)!r}, got {actual!r} or incorrect format")
                except (ArithmeticError,SyntaxError,ValueError) as exc:
                    errors.append(f"{x.coordinate}: {exc}")
            previous=row[0]
    except Exception as exc:
        errors.append(f"Cannot evaluate: {type(exc).__name__}: {exc}")
    return finish()


if __name__=="__main__":
    result=evaluate(Path(sys.argv[1]) if len(sys.argv)>1 else HERE/"gold_output.xlsx")
    print(json.dumps(result,ensure_ascii=False,indent=2))
    sys.exit(0 if result["passed"] else 1)
