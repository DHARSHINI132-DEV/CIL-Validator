"""Reads a CIL workbook into plain python objects.
Handles: options on the same tab or on another tab, a second header row for the option
block, repeated LA columns, MG2D/MGPV and P0/PO spelling variants. Sheets whose name
contains 'kwl' (manufacturer specific) or intro/glossary/validator are not validated."""
import re
from dataclasses import dataclass, field
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

FIXED_TOKENS = {"PN", "PD", "MK", "PC", "SC", "GC", "2D", "3D", "WT", "VO", "PO", "OG", "ON",
                "OD", "TO", "SO", "MGPV", "MG3D", "ON_IM", "ON_MAT", "LA", "XX"}
NUM_RE = re.compile(r"(SL|G|P|O)\d+")
ALIASES = {"MG2D": "MGPV", "P0": "PO", "OPTION TABLE": "PO", "PO OR OPTION TABLE": "PO"}
SKIP_SHEET_RE = re.compile(r"intro|glossary|validator|^tabs$|^about", re.I)


def cell_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def norm_header(v):
    if v is None:
        return ""
    s = re.sub(r"\s+", " ", str(v).strip().upper())
    s = ALIASES.get(s, s)
    m = re.fullmatch(r"OPT ?(\d+)", s)
    if m:
        s = "G" + m.group(1)
    return s


def is_known(tok):
    return tok in FIXED_TOKENS or bool(NUM_RE.fullmatch(tok))


class HeaderMap:
    def __init__(self, row_idx, row):
        self.row = row_idx
        self.cols = {}
        self.names = []
        for i, c in enumerate(row):
            t = norm_header(c)
            self.names.append(t or get_column_letter(i + 1))
            if t and is_known(t):
                self.cols.setdefault(t, []).append(i)

    def has(self, t):
        return t in self.cols

    def get(self, row, t, n=0):
        idx = self.cols.get(t)
        if not idx or n >= len(idx) or idx[n] >= len(row):
            return ""
        return cell_str(row[idx[n]])

    def all(self, row, t):
        return [self.get(row, t, n) for n in range(len(self.cols.get(t, [])))]

    def numbered(self, prefix):
        keys = [k for k in self.cols if re.fullmatch(prefix + r"\d+", k)]
        return sorted(keys, key=lambda k: int(k[len(prefix):]))


@dataclass
class Part:
    sheet: str
    row: int
    pn: str
    pd: str
    sl: list
    prices: dict
    models: dict          # {"2D": name, "3D": name}
    gs: list              # [(G header, value)]


@dataclass
class OptRow:
    sheet: str
    row: int
    po: str
    og: str
    on: str
    od: str
    so: str
    prices: dict
    mgpv: str
    mg3d: str
    on_im: str
    on_mat: str
    la: list
    table: str = ""       # option table this line belongs to (PO carried down from above)


@dataclass
class Parsed:
    parts: list = field(default_factory=list)
    opts: list = field(default_factory=list)
    cat_headers: dict = field(default_factory=dict)   # sheet -> HeaderMap
    opt_headers: dict = field(default_factory=dict)
    fixed: list = field(default_factory=list)         # (sheet,row,layer,material)
    pli: list = field(default_factory=list)           # (sheet,row,pn,layer,image)
    im_refs: list = field(default_factory=list)       # (sheet,row,value,cell) from the IM column of FIXED MATERIALS / PART-LAYER-IMAGE
    sl_issues: list = field(default_factory=list)     # (sheet,row,msg)
    rows: dict = field(default_factory=dict)          # (sheet,row) -> (row tuple, names)
    sheets_read: list = field(default_factory=list)
    sheets_unrecognised: list = field(default_factory=list)

    def detail(self, sheet, row, maxlen=450):
        rec = self.rows.get((sheet, row))
        if not rec:
            return ""
        vals, names = rec
        bits = []
        for i, v in enumerate(vals):
            s = cell_str(v)
            if s:
                nm = names[i] if i < len(names) else get_column_letter(i + 1)
                bits.append(f"{nm}={s}")
        out = " | ".join(bits)
        return out if len(out) <= maxlen else out[:maxlen] + " …"


_HINT = {"PN", "PO", "ON", "PD", "SL0", "OG", "OD"}


def _header_kind(row):
    if not _HINT.intersection(c.strip().upper() for c in row if c.__class__ is str):
        return None, None
    toks = [norm_header(c) for c in row]
    if sum(1 for t in toks if t and is_known(t)) < 4:
        return None, None
    s = set(toks)
    return ("PN" in s and "PD" in s), ("ON" in s and ("PO" in s or "OD" in s))


def _rows_fast(ws, check_formulas):
    """Rows of a fully loaded worksheet built from the cells that exist (iter_rows would create
    a blank cell object for every empty position, which is millions for a wide CIL)."""
    cells = ws._cells
    width, height = ws.max_column, ws.max_row
    rows = [[None] * width for _ in range(height)]
    for (r, c), cell in cells.items():
        if check_formulas and cell.data_type == "f":
            raise _HasFormulas()
        rows[r - 1][c - 1] = cell.value
    return [tuple(r) for r in rows]


def _iter_rows(ws, max_row=None):
    # Files written by other tools often store a wrong sheet size (e.g. A1), which makes
    # read-only mode return a single cell per row. Recompute the real size first.
    try:
        ws.reset_dimensions()
    except Exception:
        pass
    return ws.iter_rows(values_only=True, max_row=max_row)


def probe_has_catalog(path):
    """True if any sheet in the workbook has a PN + PD header row in its first 100 rows."""
    return not describe_workbook(path)["reason"]


def describe_workbook(path, probe_rows=100):
    """Why a workbook is (not) a CIL: {'reason': '' if OK, 'sheets': [...]}"""
    wb = load_workbook(path, read_only=True, data_only=True)
    sheets = []
    try:
        for ws in wb.worksheets:
            sheets.append(ws.title)
            if SKIP_SHEET_RE.search(ws.title):
                continue
            for row in _iter_rows(ws, probe_rows):
                cat, _ = _header_kind(row)
                if cat:
                    return {"reason": "", "sheets": sheets}
    finally:
        wb.close()
    used = [n for n in sheets if not SKIP_SHEET_RE.search(n)]
    return {"reason": f"no header row with both PN and PD in the first {probe_rows} rows of the sheets checked "
                      f"({', '.join(used) or 'none'}). Ignored sheets: "
                      f"{', '.join(n for n in sheets if SKIP_SHEET_RE.search(n)) or 'none'}", "sheets": sheets}


class _HasFormulas(Exception):
    pass


def parse_workbook(path, progress=None, wb=None):
    """wb: an already loaded (non data_only) workbook, reused to avoid reading the file twice.
    If the CIL contains formulas their cached values are needed, so we fall back to a read-only load."""
    if wb is not None:
        try:
            return _parse(wb, progress, check_formulas=True)
        except _HasFormulas:
            if progress:
                progress("Formulas found - reading calculated values")
    ro = load_workbook(path, read_only=True, data_only=True)
    try:
        return _parse(ro, progress, check_formulas=False)
    finally:
        ro.close()


def _trim_rows(rows):
    """Drop the empty rows at the end of a sheet (Excel formatting can make a sheet 1,000,000 rows long)."""
    end = len(rows)
    while end and not any(cell_str(c) for c in rows[end - 1]):
        end -= 1
    return rows[:end]


def parse_fast(path, progress=None):
    """Large workbooks: read with python-calamine (Rust), which is far faster and lighter than openpyxl.
    Returns the same Parsed object as parse_workbook. Falls back to openpyxl if calamine is missing."""
    try:
        from python_calamine import CalamineWorkbook
    except ImportError:
        return parse_workbook(path, progress)
    wb = CalamineWorkbook.from_path(str(path))
    data = Parsed()
    for name in wb.sheet_names:
        if SKIP_SHEET_RE.search(name):
            continue
        if progress:
            progress(f"Reading sheet {name}")
        rows = _trim_rows([tuple(r) for r in wb.get_sheet_by_name(name).to_python()])
        _read_sheet(data, name, rows)
    return data


def _parse_im(data, sheet, rows):
    """FIXED MATERIALS and PART-LAYER-IMAGE tabs: read the IM column (model names) below its header."""
    for i, row in enumerate(rows[:100]):
        for j, v in enumerate(row):
            if norm_header(v) == "IM":
                found = False
                for r in range(i + 1, len(rows)):
                    val = cell_str(rows[r][j]) if j < len(rows[r]) else ""
                    if val:
                        data.im_refs.append((sheet, r + 1, val, f"{get_column_letter(j + 1)}{r + 1}"))
                        found = True
                return found
    return False


def _read_sheet(data, name, rows):
    if _parse_main(data, name, rows) or _parse_im(data, name, rows):
        data.sheets_read.append(name)
    else:
        data.sheets_unrecognised.append(name)


def _parse(wb, progress, check_formulas):
    data = Parsed()
    for ws in wb.worksheets:
        name = ws.title
        if SKIP_SHEET_RE.search(name):
            continue
        if progress:
            progress(f"Reading sheet {name}")
        if check_formulas and hasattr(ws, "_cells"):
            rows = _rows_fast(ws, True)
        else:
            rows = [tuple(r) for r in _iter_rows(ws)]
        _read_sheet(data, name, rows)
    return data


def _parse_main(data, sheet, rows):
    cat = opt = None
    path = {}
    found = False
    cur_po = ""
    for r, row in enumerate(rows, 1):
        k_cat, k_opt = _header_kind(row)
        if k_cat is not None:
            if k_opt and not k_cat:
                cat = None          # a separate option header below ends the catalog block
            if k_cat and not k_opt:
                opt = None          # a catalog header ends any option block above it
            if k_cat:
                cat = HeaderMap(r, row)
                data.cat_headers.setdefault(sheet, cat)
                path = {}
                found = True
            if k_opt:
                opt = HeaderMap(r, row)
                data.opt_headers.setdefault(sheet, opt)
                found = True
            if k_cat or k_opt:
                continue
        if not any(cell_str(c) for c in row):
            continue
        if cat:
            pn = cat.get(row, "PN")
            levels = cat.numbered("SL")
            for lv in levels:
                v = cat.get(row, lv)
                if not v:
                    continue
                n = int(lv[2:])
                if n > 0 and not path.get(n - 1):
                    data.sl_issues.append((sheet, r, f"{lv} '{v}' has no parent heading in SL{n-1}"))
                path[n] = v
                for deeper in [k for k in path if k > n]:
                    del path[deeper]
            if pn:
                if levels and not path.get(0):
                    data.sl_issues.append((sheet, r, f"Part '{pn}' is not under any SL0 heading"))
                data.rows[(sheet, r)] = (row, cat.names)
                data.parts.append(Part(
                    sheet, r, pn, cat.get(row, "PD"),
                    [path[k] for k in sorted(path)],
                    {k: cat.get(row, k) for k in cat.numbered("P")},
                    {"2D": cat.get(row, "2D"), "3D": cat.get(row, "3D")},
                    [(k, cat.get(row, k)) for k in cat.numbered("G")]))
        if opt and (opt.get(row, "PO") or opt.get(row, "ON") or opt.get(row, "OD")):
            data.rows.setdefault((sheet, r), (row, opt.names))
            cur_po = opt.get(row, "PO") or cur_po
            data.opts.append(OptRow(
                sheet, r, opt.get(row, "PO"), opt.get(row, "OG"), opt.get(row, "ON"),
                opt.get(row, "OD"), opt.get(row, "SO"),
                {k: opt.get(row, k) for k in opt.numbered("O")},
                opt.get(row, "MGPV"), opt.get(row, "MG3D"), opt.get(row, "ON_IM"),
                opt.get(row, "ON_MAT"), [x for x in opt.all(row, "LA") if x], cur_po))
    return found
