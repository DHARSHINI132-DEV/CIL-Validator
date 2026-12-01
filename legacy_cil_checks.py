"""PLUG YOUR EXISTING CIL VALIDATOR IN HERE.
Wrap each of its checks so it returns a list of issues.Issue objects, then return them from run().
`data` is the parsed workbook (cil_reader.Parsed); `excel_path` is the file being validated.
Until you paste your logic, this returns nothing and only the new checks run."""
from issues import Issue


def run(excel_path, data):
    issues = []
    # example:
    # issues.append(Issue("Error", "Your Category", "LEG001", "message", sheet="Sheet1", row=12,
    #                     column="PN", key="TB-100", value="TB-100", row_details=data.detail("Sheet1", 12)))
    return issues
