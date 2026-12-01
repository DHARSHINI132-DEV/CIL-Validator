"""Pipeline used by the GUI (and by a command line / tests):
folder -> find CIL workbook -> scan folders -> parse -> validate -> write <name>_validated.xlsx."""
from dataclasses import dataclass, field
from pathlib import Path
import cil_reader, checks, report, legacy_cil_checks
from openpyxl import load_workbook
from scanner import FileIndex, find_cil_candidates

LOGO = Path(__file__).with_name("assets") / "logo.png"
LARGE_BYTES = 25 * 1024 * 1024        # bigger CIL workbooks are read with the fast reader and reported separately
REPORT_SUFFIXES = ("_validated", "_validator_report")


class NeedsChoice(Exception):
    def __init__(self, candidates):
        self.candidates = candidates


@dataclass
class Result:
    report_path: Path
    excel_path: Path
    counts: dict
    parts: int
    options: int
    issues: list = field(default_factory=list)


def _why_not_found(index):
    lines = [f"No CIL Excel was found in:\n{index.root}", ""]
    if not index.excels and not index.unsupported:
        lines.append(f"The folder (and its sub folders) has no .xlsx / .xlsm file. {index.total_files} other files were scanned.")
        lines.append("Select the folder that contains the CIL Excel.")
    for p in index.unsupported:
        lines.append(f"- {index.rel(p)}: .xls / .xlsb is not supported. Save it as .xlsx first.")
    for p in index.excels[:8]:
        if p.stem.lower().endswith(REPORT_SUFFIXES):
            lines.append(f"- {index.rel(p)}: skipped (already a validated copy)")
            continue
        try:
            lines.append(f"- {index.rel(p)}: {cil_reader.describe_workbook(p)['reason']}")
        except Exception as e:
            lines.append(f"- {index.rel(p)}: cannot be opened ({e}). Is it password protected or corrupt?")
    return "\n".join(lines)


def scan_folder(root, progress=None):
    index = FileIndex(root).scan(progress)
    cands = find_cil_candidates(index, cil_reader.probe_has_catalog)
    return index, cands


def run_validation(root, excel=None, index=None, report_unused=False, progress=None):
    say = progress or (lambda m: None)
    if index is None:
        index, cands = scan_folder(root, say)
        if excel is None:
            if not cands:
                raise FileNotFoundError(_why_not_found(index))
            if len(cands) > 1:
                raise NeedsChoice(cands)
            excel = cands[0]
    large = Path(excel).stat().st_size > LARGE_BYTES
    say("Reading CIL workbook" + (" (large file, fast reader)" if large else ""))
    if large:
        data = cil_reader.parse_fast(excel, say)
        if not data.cat_headers:
            raise FileNotFoundError(f"{Path(excel).name}: " + cil_reader.describe_workbook(excel)["reason"])
        wb = None
    else:
        wb = load_workbook(excel, keep_vba=Path(excel).suffix.lower() == ".xlsm")
        data = cil_reader.parse_workbook(excel, say, wb=wb)
        if not data.cat_headers:
            raise FileNotFoundError(f"{Path(excel).name}: " + cil_reader.describe_workbook(excel)["reason"])
    say("Checking CIL mapping")
    issues = checks.run_cil_checks(data)
    say("Checking models and images against folders")
    issues += checks.run_model_checks(data, index, report_unused)
    issues += checks.folder_inventory(index)
    say("Running existing validator rules")
    issues += legacy_cil_checks.run(excel, data)
    say("Writing Validator tab")
    stats = dict(parts=len(data.parts), options=len(data.opts), files=index.total_files, folders=len(index.folders))
    out, counts = report.write_report(excel, issues, root, stats, LOGO, wb=wb, separate=large)
    return Result(out, Path(excel), dict(counts), len(data.parts), len(data.opts), issues)
