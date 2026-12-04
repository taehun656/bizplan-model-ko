"""Disambiguate source labels that are also worksheet captions in the language catalog."""
import re

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

FORMULA_STRING = re.compile(r'"((?:[^"]|"")*)"')
# These names refer to engine-produced lines. Their indentation changes with model layout.
GENERATED_ROWS = {
    "revenue", "cogs", "sga", "dep", "op", "tax", "pretax", "cash", "receivables", "inventory",
    "payables", "revolver_new", "revolver_existing", "assets", "liabilities_equity", "dscr",
}


def source_collisions(path, approved):
    from english_locale import SHEETS, catalog
    exact, _, terms = catalog()
    ambiguous = set(approved).intersection(exact.keys() | terms.keys())
    if not ambiguous:
        return []
    overlap = re.compile("|".join(re.escape(text) for text in sorted(ambiguous, key=len, reverse=True)))
    # The renderer validates a temporary ZIP before publishing the .xlsm atomically.
    # Read its stream so openpyxl inspects the package independently of the staging suffix.
    with open(path, "rb") as stream:
        book = load_workbook(stream, data_only=False, read_only=False)
    try:
        origins = set()
        if "META_UserCells" in book.defined_names:
            sh, box = next(book.defined_names["META_UserCells"].destinations)
            left, top, right, bottom = range_boundaries(box)
            for row in book[sh].iter_rows(min_row=top+1,max_row=bottom,min_col=left,max_col=right,values_only=True):
                if len(row)>=2 and row[0] and row[1]:
                    origins.add((row[0],row[1]))
        reserved = set()
        for key in GENERATED_ROWS:
            name = book.defined_names.get("Audit_"+key)
            if name:
                sh, addr = next(name.destinations)
                reserved.add((sh,range_boundaries(addr)[1]))
        findings = []
        for ws in book.worksheets:
            for cell in ws._cells.values():
                val = cell.value
                if not isinstance(val,str):
                    continue
                if cell.data_type == "f":
                    # A cached lookup returning a customer label inherits its input's provenance.
                    # Literal captions embedded in formulas are audited as authored worksheet text.
                    candidates = [s.replace('""','"') for s in FORMULA_STRING.findall(val)]
                else:
                    candidates = [val]
                locked = (ws.title,cell.row) in reserved and 2 <= cell.column <= 6
                for literal in candidates:
                    prefix = None
                    if cell.column == 3 and ws.title == SHEETS["실적_BS"] and literal.count(" / ") >= 2:
                        # The first two fields are the statement section and the engine's balance class.
                        # Account names begin in the third field and can themselves contain separators.
                        prefix = " / ".join(literal.split(" / ", 2)[:2])
                    elif cell.column == 3 and ws.title == SHEETS["실적_IS"] and " · " in literal:
                        prefix = literal.split(" · ", 1)[0]
                    if locked or prefix is not None:
                        authored = literal if locked else prefix
                        matches = overlap.findall(authored)
                    elif (ws.title,cell.coordinate) in origins:
                        matches = []
                    else:
                        matches = [literal] if literal in ambiguous else []
                    if matches:
                        findings.append((ws.title, cell.coordinate, "".join(matches)))
        return findings
    finally:
        book.close()
