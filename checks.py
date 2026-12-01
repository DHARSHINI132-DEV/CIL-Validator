"""All validation rules. Each rule returns Issue objects; nothing here touches Excel or the GUI."""
import re
from collections import defaultdict
from openpyxl.utils import get_column_letter
from issues import Issue
from scanner import MODEL_EXT

PRICE_RE = re.compile(r"-?\d+(\.\d+)?")
PCT_RE = re.compile(r"\[?\d+(\.\d+)?%[1-4]\]?")
RANGE_RE = re.compile(r"RANGE-\d+(\.\d+)?-\d+(\.\d+)?-\d+(\.\d+)?", re.I)
BAD_CTRL = re.compile(r"[\x00-\x08\x0b-\x1f]|\t|\r|\n")
BAD_PN = re.compile(r"[\s*?]")


class Ctx:
    def __init__(self, data):
        self.data = data
        self.issues = []

    def add(self, sev, cat, code, msg, sheet="", row=0, col="", key="", value="", cell_override=""):
        cell = cell_override
        if row and not cell:
            rec = self.data.rows.get((sheet, row))
            names = rec[1] if rec else []
            idx = names.index(col) if col in names else 0
            cell = f"{get_column_letter(idx + 1)}{row}"
        self.issues.append(Issue(sev, cat, code, msg, sheet, row, col, key, value,
                                 self.data.detail(sheet, row) if row else "", cell))


# ----------------------------------------------------------------------------- CIL
def run_cil_checks(data):
    c = Ctx(data)
    _required_columns(c)
    _parts(c)
    tables = _tables(c)
    _g_refs(c, tables)
    _options(c, tables)
    _so_links(c, tables)
    for sheet, row, msg in data.sl_issues:
        c.add("Warning", "Structure", "CIL006", msg, sheet, row, "SL")
    return c.issues


def _required_columns(c):
    d = c.data
    if not d.cat_headers:
        c.add("Error", "Structure", "CIL001", "No catalog header row (needs PN and PD columns) found in any sheet.")
    for sheet, h in d.cat_headers.items():
        for t in ("SL0", "SL1", "PN", "PD", "P1"):
            if not h.has(t):
                c.add("Error", "Structure", "CIL001", f"Required column {t} is missing", sheet, h.row, t)
        if not any(h.has(f"G{i}") for i in range(10)):
            c.add("Error", "Structure", "CIL001", "No G0-G9 option link columns found", sheet, h.row, "G0")
    if d.cat_headers and not d.opt_headers:
        c.add("Error", "Structure", "CIL001", "No option block header (PO, OG, ON, OD) found on any sheet")
    for sheet, h in d.opt_headers.items():
        for t in ("PO", "OG", "ON", "OD"):
            if not h.has(t):
                c.add("Error", "Structure", "CIL001", f"Required option column {t} is missing", sheet, h.row, t)
        if not h.has("XX"):                 # XX marks the end of the option data; only the options tab needs it
            c.add("Warning", "Structure", "CIL001", "XX end-of-data column is missing from the options tab", sheet, h.row, "XX")


def _parts(c):
    seen = {}
    for p in c.data.parts:
        if p.pn in seen:
            f = seen[p.pn]
            c.add("Error", "Part Number", "CIL002",
                  f"Duplicate part number (first used at {f.sheet} row {f.row})",
                  p.sheet, p.row, "PN", p.pn, p.pn)
        else:
            seen[p.pn] = p
        if BAD_PN.search(p.pn):
            c.add("Error", "Part Number", "CIL003", "Part number contains a space or wildcard (* ?)",
                  p.sheet, p.row, "PN", p.pn, p.pn)
        if not p.pd:
            c.add("Warning", "Part Number", "CIL004", "Part description (PD) is empty", p.sheet, p.row, "PD", p.pn)
        if "P1" in p.prices and not p.prices["P1"]:
            c.add("Error", "Pricing", "CIL005", "Base price P1 is empty", p.sheet, p.row, "P1", p.pn)
        for k, v in p.prices.items():
            _price(c, v, k, p.sheet, p.row, p.pn, allow_pct=False)
        _text(c, p.pd, "PD", p.sheet, p.row, p.pn)
    c.data._pn_set = set(seen)


def _price(c, v, col, sheet, row, key, allow_pct):
    if not v or PRICE_RE.fullmatch(v) or (allow_pct and PCT_RE.fullmatch(v)):
        return
    why = "contains $ or a comma - use 4124.00 not $4,124.00" if re.search(r"[$,]", v) else "is not a valid number"
    if allow_pct and "%" in v:
        why = "has an invalid % upcharge, use e.g. [10%1] with a rounding code 1-4"
    c.add("Error", "Pricing", "CIL007", f"Price {why}", sheet, row, col, key, v)


def _text(c, v, col, sheet, row, key):
    if not v:
        return
    if BAD_CTRL.search(v):
        c.add("Error", "Text", "CIL008", "Contains a tab / line break / control character", sheet, row, col, key, v[:60])


def _tables(c):
    """Group option rows into tables. A table starts at a non blank PO; rows with a blank PO
    belong to the current table. Same name repeated contiguously is fine."""
    tables = {}   # name -> list[OptRow]
    first = {}
    by_sheet = defaultdict(list)
    for o in c.data.opts:
        by_sheet[o.sheet].append(o)
    for sheet, rows in by_sheet.items():
        cur = None
        for o in rows:
            if o.po:
                if o.po != cur:
                    if o.po in tables:
                        f = first[o.po]
                        c.add("Error", "Option Mapping", "CIL020",
                              f"Option table defined more than once (first at {f[0]} row {f[1]})",
                              o.sheet, o.row, "PO", o.po, o.po)
                    else:
                        tables[o.po] = []
                        first[o.po] = (o.sheet, o.row)
                cur = o.po
            elif cur is None:
                c.add("Error", "Option Mapping", "CIL029", "Option row has no option table name (PO) above it",
                      o.sheet, o.row, "PO", "", o.on)
                continue
            tables.setdefault(cur, [])
            if o.po == cur or not o.po:
                tables[cur].append(o)
    c.data._first_table_row = first
    return tables


def _g_refs(c, tables):
    lower = {}
    for t in tables:
        lower.setdefault(t.lower(), t)
    used = set()
    for p in c.data.parts:
        seen_in_part = {}
        blank_before = None
        for col, v in p.gs:
            if not v:
                if blank_before is None:
                    blank_before = col
                continue
            if blank_before:
                c.add("Warning", "Option Mapping", "CIL011",
                      f"{col} is filled but {blank_before} before it is empty (option sequence gap)",
                      p.sheet, p.row, col, p.pn, v)
                blank_before = None
            if v in seen_in_part:
                c.add("Error", "Option Mapping", "CIL012",
                      f"Option table already used in {seen_in_part[v]} of this part (one value per option group)",
                      p.sheet, p.row, col, p.pn, v)
            seen_in_part[v] = col
            if v in tables:
                used.add(v)
            elif v.lower() in lower:
                c.add("Error", "Option Mapping", "CIL010",
                      f"Option table '{v}' differs in case from '{lower[v.lower()]}' (must match exactly)",
                      p.sheet, p.row, col, p.pn, v)
                used.add(lower[v.lower()])
            else:
                c.add("Error", "Option Mapping", "CIL010",
                      f"{col} points to option table '{v}' which does not exist in the PO column",
                      p.sheet, p.row, col, p.pn, v)
    c.data._used_tables = used


def _options(c, tables):
    for name, rows in tables.items():
        sheet, frow = c.data._first_table_row.get(name, ("", 0))
        real = [o for o in rows if o.on]
        if not real:
            c.add("Error", "Option Mapping", "CIL021", "Option table has no option codes (ON)", sheet, frow, "ON", name, name)
        seen = {}
        for o in rows:
            if not o.on:
                c.add("Error", "Option Mapping", "CIL023", "Option line has no option code (ON)", o.sheet, o.row, "ON", name, o.od)
                continue
            if o.on in seen and not o.on.upper().startswith("RANGE"):
                c.add("Error", "Option Mapping", "CIL024",
                      f"Duplicate option code in table (first at row {seen[o.on]})", o.sheet, o.row, "ON", name, o.on)
            seen.setdefault(o.on, o.row)
            if not o.od:
                c.add("Error", "Option Mapping", "CIL025", "Option description (OD) is empty", o.sheet, o.row, "OD", name, o.on)
            if o.on.upper().startswith("RANGE"):
                if not RANGE_RE.fullmatch(o.on):
                    c.add("Error", "Option Mapping", "CIL026", "Malformed RANGE, expected RANGE-min-max-increment",
                          o.sheet, o.row, "ON", name, o.on)
                elif "_" not in o.od:
                    c.add("Warning", "Option Mapping", "CIL026", "RANGE option description should contain _ for the value",
                          o.sheet, o.row, "OD", name, o.od)
            for k, v in o.prices.items():
                _price(c, v, k, o.sheet, o.row, name, allow_pct=True)
            _text(c, o.od, "OD", o.sheet, o.row, name)
            _text(c, o.og, "OG", o.sheet, o.row, name)


def _so_links(c, tables):
    lower = {t.lower(): t for t in tables}
    graph = defaultdict(set)
    for name, rows in tables.items():
        for o in rows:
            if not o.so:
                continue
            if o.so in tables:
                graph[name].add(o.so)
                c.data._used_tables.add(o.so)
            elif o.so.lower() in lower:
                c.add("Error", "Option Mapping", "CIL030",
                      f"Sub option '{o.so}' differs in case from '{lower[o.so.lower()]}'", o.sheet, o.row, "SO", name, o.so)
                c.data._used_tables.add(lower[o.so.lower()])
            else:
                c.add("Error", "Option Mapping", "CIL030",
                      f"Sub option points to table '{o.so}' which does not exist", o.sheet, o.row, "SO", name, o.so)
    # cycles: the chain would loop forever instead of ending
    state, stack, reported = {}, [], set()

    def dfs(n):
        state[n] = 1
        stack.append(n)
        for m in sorted(graph.get(n, ())):
            if state.get(m, 0) == 0:
                dfs(m)
            elif state[m] == 1:
                cyc = stack[stack.index(m):] + [m]
                key = frozenset(cyc)
                if key not in reported:
                    reported.add(key)
                    sheet, row = c.data._first_table_row.get(m, ("", 0))
                    c.add("Error", "Option Mapping", "CIL031",
                          "Sub option loop (never ends): " + " -> ".join(cyc), sheet, row, "SO", m, m)
        stack.pop()
        state[n] = 2

    for t in list(graph):
        if state.get(t, 0) == 0:
            dfs(t)


# ----------------------------------------------------------------------------- Models
def run_model_checks(data, index, report_unused=False, max_listed=500):
    c = Ctx(data)
    cache = {}
    referenced = set()

    def check(kind, label, val, sheet, row, key, cell=""):
        if not val:
            return
        if val.lower().startswith("nogra"):
            return
        referenced.add(val.lower().rsplit(".", 1)[0] if "." in val and val.lower().endswith(tuple(MODEL_EXT)) else val.lower())
        k = (kind, val)
        if k not in cache:
            cache[k] = index.lookup(val, kind)
        state, paths = cache[k]
        what = "Model" if kind == "model" else "Image"
        cat = "Model Mapping" if kind == "model" else "Image Mapping"
        code = "MOD" if kind == "model" else "IMG"
        if state == "missing":
            c.add("Error", cat, code + "001", f"{what} file '{val}' mapped in {label} was not found in any folder",
                  sheet, row, label, key, val, cell_override=cell)
        elif state == "wrongext":
            found = ", ".join(sorted({index.rel(p) for p in paths})[:3])
            c.add("Error", cat, code + "002", f"A file named '{val}' exists but is not a valid {what.lower()} type: {found}",
                  sheet, row, label, key, val, cell_override=cell)
        elif state == "case":
            found = ", ".join(sorted({p.name for p in paths})[:3])
            c.add("Warning", cat, code + "003", f"{what} name differs in letter case from the file on disk: {found}",
                  sheet, row, label, key, val, cell_override=cell)
        else:
            if any(index.sizes.get(p, 1) == 0 for p in paths):
                c.add("Error", cat, code + "004", f"{what} file '{val}' exists but is empty (0 bytes)",
                      sheet, row, label, key, val, cell_override=cell)

    for p in data.parts:
        check("model", "2D", p.models["2D"], p.sheet, p.row, p.pn)
        check("model", "3D", p.models["3D"], p.sheet, p.row, p.pn)
    for o in data.opts:
        key = f"{o.table}/{o.on}" if o.on else o.table
        check("model", "MGPV", o.mgpv, o.sheet, o.row, key)
        check("model", "MG3D", o.mg3d, o.sheet, o.row, key)
        check("image", "ON_IM", o.on_im, o.sheet, o.row, key)
        check("image", "ON_MAT", o.on_mat, o.sheet, o.row, key)
    # FIXED MATERIALS / PART-LAYER-IMAGE: the only rule is that the IM value exists somewhere under the
    # selected folder. Each tab is reported on its own; these values are not run through the other checks.
    for sheet, row, val, cell in data.im_refs:
        if val.lower().startswith("nogra"):
            continue
        present = [index.lookup(val, k)[0] for k in ("model", "image")]
        if all(st == "missing" for st in present):
            c.add("Error", "IM Mapping", "IM001", f"IM '{val}' on {sheet} was not found in any folder",
                  sheet, row, "IM", sheet, val, cell_override=cell)
        else:
            referenced.add(val.lower())

    if report_unused:
        un = [f for files in index.by_name.values() for f in files
              if f.suffix.lower() in MODEL_EXT and f.stem.lower() not in referenced]
        for p in sorted(un)[:max_listed]:
            c.add("Info", "Unused File", "MOD900", "Model file is not mapped anywhere in the CIL", value=index.rel(p))
        if len(un) > max_listed:
            c.add("Info", "Unused File", "MOD900", f"... and {len(un) - max_listed} more unused model files")
    return c.issues


def folder_inventory(index, limit=40):
    out = []
    for i, (folder, ctr) in enumerate(sorted(index.folders.items(), key=lambda kv: str(kv[0]).lower())):
        if i >= limit:
            out.append(Issue("Info", "Folder Scan", "SCN001", f"... {len(index.folders) - limit} more folders not listed"))
            break
        n = sum(ctr.values())
        types = ", ".join(f"{e} {k}" for e, k in ctr.most_common(4))
        out.append(Issue("Info", "Folder Scan", "SCN001", f"{n} files" + (f" ({types})" if types else ""),
                         value=index.rel(folder) if folder != index.root else "(selected folder)"))
    return out
