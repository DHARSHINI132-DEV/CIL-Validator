"""Copies the workbook to <name>_validated.xlsx and adds the 'Validator' tab."""
import datetime
from copy import copy
from dataclasses import replace as _dc_replace
from pathlib import Path
from collections import Counter
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from issues import SEVERITIES

COLS = [("Severity", 10), ("Category", 16), ("Column", 10), ("Mapped Value", 60), ("Go to", 9)]
FILL = {"Error": "F4B6B6", "Warning": "F9C9A0", "Info": "BDD7EE"}     # pastel shade per severity
FONT_COL = {"Error": "B42318", "Warning": "B54708", "Info": "175CD3"}
TEAL = "0F766E"
PASTEL = "CFE8FF"            # pastel blue shade on the cell that the Open link jumps to
SHEET = "Validator"


def output_path(excel, separate=False):
    excel = Path(excel)
    if separate:
        return excel.with_name(f"{excel.stem}_validator_report.xlsx")
    return excel.with_name(f"{excel.stem}_validated{excel.suffix}")


def group_repeats(issues):
    """Same message for the same value (e.g. the same missing image on 40 rows) becomes one line."""
    groups, order = {}, []
    for it in issues:
        k = (it.severity, it.category, it.code, it.message, it.value)
        if k not in groups:
            groups[k] = {"first": it, "where": []}
            order.append(k)
        if it.row:
            groups[k]["where"].append(f"{it.sheet} {it.row}" if it.sheet else str(it.row))
        else:
            groups[k]["where"].append("")
    out = []
    for k in order:
        g = groups[k]
        it = g["first"]
        n = len(g["where"])
        if n > 1:
            places = [w for w in g["where"] if w]
            shown = ", ".join(places[:8]) + (f" ... (+{len(places) - 8} more)" if len(places) > 8 else "")
            msg = f"{it.message} ({n} times" + (f": {shown})" if shown else ")")
            it = _dc_replace(it, message=msg, row_details="")
        out.append(it)
    return out


NOTE_TEXT = {"Error": "9C0006", "Warning": "833C0B", "Info": "1F4E78"}      # hover note text colour
NOTE_BACK = {"Error": "FADBD8", "Warning": "FDEBD0", "Info": "D6EAF8"}      # hover note background


def colour_notes(path, notes):
    """Colour the hover notes of the Validator tab by severity. openpyxl writes plain notes, so the
    saved file is patched: the note text gets a colour (rich text) and the note box a background."""
    import re
    import zipfile
    if not notes:
        return
    path = Path(path)
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as zin:
        names = zin.namelist()
        parts = {n: zin.read(n) for n in names}
    for name in names:
        m = re.fullmatch(r"xl/comments/comment(\d+)\.xml", name)
        if not m or b"<author>CIL Validator</author>" not in parts[name]:
            continue
        num = m.group(1)
        cxml = parts[name].decode("utf-8")
        vml_name = f"xl/drawings/commentsDrawing{num}.vml"
        if vml_name not in parts:
            continue
        cells = {}

        def rich(mo):
            ref = mo.group(1)
            if ref not in notes:
                return mo.group(0)
            cells[ref] = notes[ref]
            sev = notes[ref]
            run = ('<rPr><b/><sz val="9"/><color rgb="FF%s"/><rFont val="Tahoma"/><family val="2"/></rPr>'
                   % NOTE_TEXT.get(sev, "000000"))
            return f'<comment ref="{ref}"{mo.group(2)}><text><r>{run}<t xml:space="preserve">{mo.group(3)}</t></r></text></comment>'

        cxml = re.sub(r'<comment ref="([A-Z]+\d+)"([^>]*)><text><t>(.*?)</t></text></comment>', rich, cxml, flags=re.S)
        parts[name] = cxml.encode("utf-8")
        if not cells:
            continue
        vml = parts[vml_name].decode("utf-8")
        pos = {}
        for ref in cells:
            col = re.match(r"[A-Z]+", ref).group(0)
            row = int(ref[len(col):])
            pos[(row - 1, ord(col) - ord("A"))] = ref

        def shade(mo):
            block = mo.group(0)
            r_ = re.search(r"<\w+:Row>(\d+)</\w+:Row>", block)
            c_ = re.search(r"<\w+:Column>(\d+)</\w+:Column>", block)
            if not r_ or not c_:
                return block
            ref = pos.get((int(r_.group(1)), int(c_.group(1))))
            if not ref:
                return block
            back = "#" + NOTE_BACK.get(cells[ref], "FFFFE1")
            block = re.sub(r'fillcolor="[^"]*"', f'fillcolor="{back}"', block)
            block = re.sub(r'color2="[^"]*"', f'color2="{back}"', block)
            return block

        parts[vml_name] = re.sub(r"<(\w+):shape\b.*?</\1:shape>", shade, vml, flags=re.S).encode("utf-8")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            zout.writestr(n, parts[n])
    tmp.replace(path)


def detail_note(it):
    lines = [it.message]
    if it.sheet:
        lines.append(f"Sheet: {it.sheet}" + (f", row {it.row}" if it.row else ""))
    if it.column:
        lines.append(f"Column: {it.column}")
    if it.value:
        lines.append(f"Value: {it.value}")
    note = Comment("\n".join(lines), "CIL Validator")
    note.width, note.height = 380, 120
    return note


def write_report(excel, issues, root, stats, logo_path=None, wb=None, separate=False):
    """separate=False: copy of the CIL with a Validator tab (small files).
    separate=True: a small report file with only the Validator tab (large files, the CIL is not re-saved);
    its Open links point to the CIL in the same folder."""
    excel = Path(excel)
    if separate:
        wb = Workbook()
        wb.remove(wb.active)
        ws = wb.create_sheet(SHEET)
    else:
        if wb is None:
            wb = load_workbook(excel, keep_vba=excel.suffix.lower() == ".xlsm")
        if SHEET in wb.sheetnames:
            del wb[SHEET]
        ws = wb.create_sheet(SHEET)
    order = {s: i for i, s in enumerate(SEVERITIES)}
    issues = sorted(issues, key=lambda i: (order.get(i.severity, 9), i.sheet, i.row, i.code))
    if not separate:
        for it in issues:                               # shade every affected cell in the copied CIL sheet
            if it.sheet and it.row and it.sheet in wb.sheetnames:
                wb[it.sheet][it.cell or f"A{it.row}"].fill = PatternFill("solid", fgColor=PASTEL)
    issues = group_repeats(issues)
    counts = Counter(i.severity for i in issues)

    ws["A1"] = "CIL Validator"
    ws["A1"].font = Font(size=16, bold=True, color=TEAL)
    ws["C1"] = f"{counts['Error']} errors   |   {counts['Warning']} warnings   |   {counts['Info']} info"
    ws["C1"].font = Font(size=12, bold=True)
    ws["A2"] = (f"File: {excel.name}   |   Folder: {root}   |   Run: {datetime.datetime.now():%Y-%m-%d %H:%M}   |   "
                f"{stats.get('parts', 0)} part numbers, {stats.get('options', 0)} option lines, "
                f"{stats.get('files', 0)} files in {stats.get('folders', 0)} folders scanned")
    ws["A2"].font = Font(italic=True, color="555555")

    hdr = 4
    thin = Side(style="thin", color="D0D0D0")
    for i, (name, width) in enumerate(COLS, 1):
        c = ws.cell(hdr, i, name)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = width

    # style templates on a scratch sheet: copying a ready style is far faster than building one per cell
    tmp = wb.create_sheet("_tmpstyle")
    def tpl(font=None, fill=None, wrap=False):
        c = tmp.cell(1, 1)
        c.alignment = Alignment(vertical="top", wrap_text=wrap)
        c.border = Border(bottom=thin)
        c.font = font or Font()
        c.fill = fill or PatternFill()
        st = copy(c._style)
        tmp.cell(1, 1)._style = copy(tmp.cell(2, 2)._style)
        return st
    base, wrap = tpl(), tpl(wrap=True)
    link = tpl(Font(color="0563C1", underline="single"))
    sev = {k: tpl(Font(bold=True, color=FONT_COL[k]), PatternFill("solid", fgColor=v)) for k, v in FILL.items()}
    notes = {}                                          # cell -> severity, to colour the hover notes
    for n, it in enumerate(issues, 1):
        r = hdr + n
        vals = [it.severity, it.category, it.column, it.value, ""]
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v)
            c._style = copy(wrap if i == 4 else base)
            if i == 1:                                      # detail shows only when hovering the Severity cell
                c.comment = detail_note(it)
                notes[f"A{r}"] = it.severity
        if it.severity in sev:
            ws.cell(r, 1)._style = copy(sev[it.severity])
        if it.sheet and it.row and (separate or it.sheet in wb.sheetnames):
            target = it.cell or f"A{it.row}"
            g = ws.cell(r, len(COLS))
            if separate:
                g.value = f'=HYPERLINK("[{excel.name}]\'{it.sheet}\'!{target}","Open")'
            else:
                g.value = f'=HYPERLINK("#\'{it.sheet}\'!{target}","Open")'
            g._style = copy(link)
            if not separate and it.severity in ("Error", "Warning") and it.cell:
                # the cell the Open link jumps to is shown in red in this copy
                wb[it.sheet][it.cell].fill = PatternFill("solid", fgColor="FF0000")
    del wb["_tmpstyle"]
    if not issues:
        ws.cell(hdr + 1, 2, "No issues found")
    ws.auto_filter.ref = f"A{hdr}:{get_column_letter(len(COLS))}{max(hdr, hdr + len(issues))}"
    ws.freeze_panes = ws.cell(hdr + 1, 1)
    ws.sheet_properties.tabColor = TEAL

    out = output_path(excel, separate)
    try:
        wb.save(out)
    except PermissionError:
        out = out.with_name(f"{out.stem}_{datetime.datetime.now():%H%M%S}{out.suffix}")
        wb.save(out)
    colour_notes(out, notes)
    return out, counts
