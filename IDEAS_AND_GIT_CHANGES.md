# CIL Validator – ideas and the changes to make in the git repo

I could not see your repo, so this is written as a drop-in package (Python + Tkinter, Windows friendly).
When you send me your existing CIL validator, I will merge it into `legacy_cil_checks.py` and remove duplicate rules.

## 1. How it works

1. User opens the app (logo on the window); the **folder picker opens straight away** (one folder only). The button re-runs it.
2. Clicking **Open** on a Validator row jumps to the exact cell, which is also coloured in the _validated copy.
3. The tool scans that folder and **every sub folder, whatever it is called** (Models, ON_MAT, ON_IM, 2D, 3D ...).
   Folder names are never hard coded; all files are indexed by name.
4. It finds the CIL workbook inside the folder (a sheet with PN + PD columns). If several, a chooser pops up.
5. It validates and writes `<name>_validated.xlsx` next to the original, with a new **Validator** tab.
   The original file is never changed. Sheets named Intro / Glossary / Fixed Materials / Part-Layer-Image are ignored. The catalog sheet can have any name (often the manufacturer's code, e.g. KWL); it is found by its PN + PD headers.

## 2. Checks (what ends up in the Validator tab)

| Area | Code | Rule |
|---|---|---|
| Models | MOD001 | 2D / 3D / MGPV / MG3D name not found in any folder (shows model name + the full row) |
| Models | MOD002 / 003 / 004 / 005 | file exists with wrong type / differs in letter case / is 0 bytes  |
| Images | IMG001-004 | ON_IM and ON_MAT images missing in folders |
| Mapping | CIL010 | G0-G9 points to an option table that is not in PO (also case mismatch) |
| Mapping | CIL011 / 012 | gap in G sequence (G1 filled, G0 blank) / same table twice in one part |
| Mapping | CIL020-029 | duplicate table, empty table, missing ON/OD, duplicate ON, bad RANGE |
| Mapping | CIL030 / 031 | SO points to missing table / SO loop that never ends |
| Parts | CIL002-005 | duplicate PN, space or wildcard in PN, empty PD, empty P1 |
| Pricing | CIL007 | $ or comma in price, non numeric, bad % upcharge |
| Structure | CIL001 / 006 | missing required column / SL heading with no parent |
| Text | CIL008 | tab, line break, control char |

Every row of the tab has: Severity, Category, Code, Sheet, Row, Column, Part No/Table, Mapped Value,
Issue, **Row Details (the whole line)** and a clickable **Go to** link to that cell. Filter is on.
A folder inventory (files per folder) is added as Info lines so you can see what was scanned.

## 3. Changes in the git repo

New files (copy the whole `cil_validator/` folder or merge into your tree):

```
app.py                 NEW  launcher: logo, pop-up prompt, folder picker, progress, result dialog
core.py                NEW  pipeline: scan -> parse -> CIL checks -> model checks -> write report
scanner.py             NEW  indexes all folders/files, finds the CIL workbook, file lookup rules
cil_reader.py          NEW  reads SL/PN/PD/P/2D/3D/G/PO/OG/ON/OD/O/SO/MGPV/MG3D/ON_IM/ON_MAT/LA,
                            options on same tab or another tab, repeated LA columns
checks.py              NEW  all rules above
report.py              NEW  copies workbook as <name>_validated.xlsx and adds the Validator tab
issues.py              NEW  one Issue record shared by old and new checks
legacy_cil_checks.py   NEW  EMPTY HOOK - paste your existing validator here (see below)
make_logo.py + assets/ NEW  logo.png / logo.ico
requirements.txt       NEW  openpyxl, Pillow
```

Existing repo changes:

1. **Entry point**: replace the old "pick an Excel file" / upload step with `app.py` (or call `core.run_validation(folder)` from your own UI).
2. **Existing CIL validator**: put its checks in `legacy_cil_checks.run(excel_path, data)` and return `Issue(...)` objects
   instead of writing/printing errors. Delete any rule that `checks.py` already covers.
3. **Output**: remove any code that writes errors to console/CSV; `report.write_report` now does it in the `Validator` tab.
4. **.gitignore**: add `*_validated.xlsx`, `__pycache__/`, `dist/`, `build/`.
5. **Build** (optional, for users without Python):
   `pyinstaller --noconsole --onefile --icon assets/logo.ico --add-data "assets;assets" app.py`

## 4. Assumptions to confirm

- Model names in 2D/3D/MGPV/MG3D are matched by file name **with or without** extension (.dwg etc.), case-insensitive with a warning.
- Any model value starting with `nogra` is ignored (not looked up, not listed).
- A blank PO on an option row means "same table as the row above".
- Option prices allow `[10%1]` style % upcharges (rounding code 1-4).
- Glossary, Fixed Materials and Part-Layer-Image sheets are ignored completely.
- Saving rebuilds the workbook with openpyxl: formulas and formatting are kept, but pictures/charts inside the CIL are not.

## 5. More ideas (not built yet)

- "Did you mean ..." suggestion for each missing model (closest file name).
- Check LA layer names against real layers inside the DWG/DXF (needs ezdxf for DXF or a DWG->DXF converter).
- Per manufacturer config file (JSON) for extra folder names, extra header aliases, extra file types.
- Highlight the bad cell in a copy of the CIL tab (red fill) in addition to the Validator tab.
- Export the issue list to CSV, and a command line mode for CI / batch runs over many manufacturers.
- Cache the folder scan so re-runs on network drives are fast.
