"""Shared issue record. Your existing CIL validator should return/convert to this."""
from dataclasses import dataclass

SEVERITIES = ("Error", "Warning", "Info")


@dataclass
class Issue:
    severity: str          # Error | Warning | Info
    category: str          # e.g. "Model Mapping", "Option Mapping", "Structure"
    code: str              # e.g. MOD001
    message: str
    sheet: str = ""
    row: int = 0           # 1-based Excel row, 0 = not row specific
    column: str = ""       # header name, e.g. 3D, G1, SO
    key: str = ""          # part number or option table the line belongs to
    value: str = ""        # the offending value, e.g. the model name
    row_details: str = ""  # whole line as HEADER=value | ...
    cell: str = ""         # exact cell of the problem, e.g. P5 (used by the Open link)
