from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.table import Table, TableStyleInfo

# Create workbook and sheets
wb = Workbook()
ws = wb.active
ws.title = "Applications"
lists = wb.create_sheet("Lists")

# Column definitions (includes requested + optional analytics columns)
columns = [
    ("Job Title", 28),
    ("Company", 24),
    ("Platform", 18),
    ("Job Link", 44),
    ("Applied Date", 14),
    ("Reached Manager", 16),          # Yes/No dropdown (checkbox-style)
    ("Manager Responded", 18),        # Yes/No dropdown (checkbox-style)
    ("Response Useful", 16),          # Yes/No dropdown (checkbox-style)
    ("Outcome", 22),                  # dropdown + conditional row colors
    ("Follow-up Date", 14),
    # Optional analytics columns (as requested)
    ("Role Fit Score (1-5)", 18),
    ("Resume Version", 16),
    ("Referral / Warm Intro", 18),
    ("Seniority Match", 16),
    ("Location / Remote Fit", 20),
    ("Salary Match", 14),
    ("Keywords Matched", 16),
    ("Keywords Match Count", 18),
    ("Manager Notes", 38),            # at the end
]

# Styling
header_fill = PatternFill("solid", fgColor="1F4E79")  # dark blue
header_font = Font(color="FFFFFF", bold=True)
center = Alignment(vertical="center", horizontal="center", wrap_text=True)
left_wrap = Alignment(vertical="top", horizontal="left", wrap_text=True)

# Write headers + widths
for col_idx, (name, width) in enumerate(columns, start=1):
    cell = ws.cell(row=1, column=col_idx, value=name)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = center
    ws.column_dimensions[get_column_letter(col_idx)].width = width

ws.freeze_panes = "A2"
ws.row_dimensions[1].height = 30

# Lists sheet headers
list_headers = ["JobTitles", "Platforms", "YesNo", "Outcomes", "RoleFit", "ResumeVersions",
                "SeniorityMatch", "LocationFit", "SalaryMatch"]
for col_idx, h in enumerate(list_headers, start=1):
    c = lists.cell(row=1, column=col_idx, value=h)
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E1F2")
    c.alignment = center

# Populate default lists
platforms = ["LinkedIn", "Indeed", "Wellfound", "Glassdoor", "Welcome to the Jungle"]
yesno = ["No", "Yes"]
outcomes = [
    "Pending",
    "Rejection email",
    "Interview scheduled",
    "Interview completed",
    "2nd interview scheduled",
    "2nd interview completed",
    "3rd interview scheduled",
    "3rd interview completed",
    "Offer",
    "Withdrew",
    "Ghosted",
]
rolefit = [1, 2, 3, 4, 5]
resume_versions = ["A", "B", "C"]
seniority = ["Under", "Match", "Over"]
location_fit = ["Remote", "Hybrid", "Onsite", "Relocation OK", "Not compatible", "Unknown"]
salary_match = ["Yes", "No", "Not listed", "Unknown"]

# Helper to write list down a column starting from row 2
def write_list(col, values):
    for i, v in enumerate(values, start=2):
        lists.cell(row=i, column=col, value=v)

write_list(2, platforms)
write_list(3, yesno)
write_list(4, outcomes)
write_list(5, rolefit)
write_list(6, resume_versions)
write_list(7, seniority)
write_list(8, location_fit)
write_list(9, salary_match)

# Job titles note (user fills A2:A500)
lists["A2"] = "(Add job titles here to populate Job Title dropdown)"
lists["A2"].font = Font(color="808080", italic=True)

# Column widths on Lists
lists.column_dimensions["A"].width = 48
lists.column_dimensions["B"].width = 24
lists.column_dimensions["C"].width = 10
lists.column_dimensions["D"].width = 26
lists.column_dimensions["E"].width = 10
lists.column_dimensions["F"].width = 16
lists.column_dimensions["G"].width = 16
lists.column_dimensions["H"].width = 20
lists.column_dimensions["I"].width = 14

# Add formatted tables for the lists (so users can easily extend within the range)
def add_table(ws_, ref, name):
    tab = Table(displayName=name, ref=ref)
    style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showColumnStripes=False)
    tab.tableStyleInfo = style
    ws_.add_table(tab)

# Fixed ranges (large enough to extend without breaking dropdowns)
add_table(lists, "A1:A500", "tblJobTitles")
add_table(lists, "B1:B100", "tblPlatforms")
add_table(lists, "C1:C10", "tblYesNo")
add_table(lists, "D1:D200", "tblOutcomes")
add_table(lists, "E1:E10", "tblRoleFit")
add_table(lists, "F1:F20", "tblResumeVer")
add_table(lists, "G1:G20", "tblSeniority")
add_table(lists, "H1:H50", "tblLocationFit")
add_table(lists, "I1:I20", "tblSalaryMatch")

# Data validations (range-based so they work everywhere)
dv_job = DataValidation(type="list", formula1="=Lists!$A$2:$A$500", allow_blank=True)
dv_platform = DataValidation(type="list", formula1="=Lists!$B$2:$B$100", allow_blank=True)
dv_yesno = DataValidation(type="list", formula1="=Lists!$C$2:$C$10", allow_blank=True)
dv_outcome = DataValidation(type="list", formula1="=Lists!$D$2:$D$200", allow_blank=True)
dv_rolefit = DataValidation(type="list", formula1="=Lists!$E$2:$E$10", allow_blank=True)
dv_resume = DataValidation(type="list", formula1="=Lists!$F$2:$F$20", allow_blank=True)
dv_seniority = DataValidation(type="list", formula1="=Lists!$G$2:$G$20", allow_blank=True)
dv_location = DataValidation(type="list", formula1="=Lists!$H$2:$H$50", allow_blank=True)
dv_salary = DataValidation(type="list", formula1="=Lists!$I$2:$I$20", allow_blank=True)

for dv in [dv_job, dv_platform, dv_yesno, dv_outcome, dv_rolefit, dv_resume, dv_seniority, dv_location, dv_salary]:
    ws.add_data_validation(dv)

# Apply validations to data entry rows
max_row = 1000

# Column mapping (1-indexed)
COL_JOB = 1
COL_PLATFORM = 3
COL_APPLIED_DATE = 5
COL_REACHED = 6
COL_RESPONDED = 7
COL_USEFUL = 8
COL_OUTCOME = 9
COL_FOLLOWUP_DATE = 10
COL_ROLEFIT = 11
COL_RESUME = 12
COL_REFERRAL = 13
COL_SENIORITY = 14
COL_LOCATION = 15
COL_SALARY = 16
COL_KEYWORDS_YN = 17
COL_KEYWORDS_COUNT = 18

dv_job.add(f"{get_column_letter(COL_JOB)}2:{get_column_letter(COL_JOB)}{max_row}")
dv_platform.add(f"{get_column_letter(COL_PLATFORM)}2:{get_column_letter(COL_PLATFORM)}{max_row}")
dv_yesno.add(f"{get_column_letter(COL_REACHED)}2:{get_column_letter(COL_USEFUL)}{max_row}")
dv_outcome.add(f"{get_column_letter(COL_OUTCOME)}2:{get_column_letter(COL_OUTCOME)}{max_row}")

dv_rolefit.add(f"{get_column_letter(COL_ROLEFIT)}2:{get_column_letter(COL_ROLEFIT)}{max_row}")
dv_resume.add(f"{get_column_letter(COL_RESUME)}2:{get_column_letter(COL_RESUME)}{max_row}")
dv_yesno.add(f"{get_column_letter(COL_REFERRAL)}2:{get_column_letter(COL_REFERRAL)}{max_row}")
dv_seniority.add(f"{get_column_letter(COL_SENIORITY)}2:{get_column_letter(COL_SENIORITY)}{max_row}")
dv_location.add(f"{get_column_letter(COL_LOCATION)}2:{get_column_letter(COL_LOCATION)}{max_row}")
dv_salary.add(f"{get_column_letter(COL_SALARY)}2:{get_column_letter(COL_SALARY)}{max_row}")
dv_yesno.add(f"{get_column_letter(COL_KEYWORDS_YN)}2:{get_column_letter(COL_KEYWORDS_YN)}{max_row}")

# Date formats + alignment
for r in range(2, max_row + 1):
    ws.cell(row=r, column=COL_APPLIED_DATE).number_format = "yyyy-mm-dd"
    ws.cell(row=r, column=COL_FOLLOWUP_DATE).number_format = "yyyy-mm-dd"
    for c in range(1, len(columns) + 1):
        ws.cell(row=r, column=c).alignment = left_wrap

# Conditional formatting for Outcome column colors (apply to entire row)
red_fill = PatternFill("solid", fgColor="F8CBAD")     # rejection
yellow_fill = PatternFill("solid", fgColor="FFF2CC")  # scheduled
green_fill = PatternFill("solid", fgColor="C6E0B4")   # completed/offer
gray_fill = PatternFill("solid", fgColor="E7E6E6")    # ghosted

last_col_letter = get_column_letter(len(columns))

ws.conditional_formatting.add(
    f"A2:{last_col_letter}{max_row}",
    FormulaRule(formula=['$I2="Rejection email"'], fill=red_fill)
)
ws.conditional_formatting.add(
    f"A2:{last_col_letter}{max_row}",
    FormulaRule(formula=['OR($I2="Interview scheduled",$I2="2nd interview scheduled",$I2="3rd interview scheduled")'], fill=yellow_fill)
)
ws.conditional_formatting.add(
    f"A2:{last_col_letter}{max_row}",
    FormulaRule(formula=['OR($I2="Interview completed",$I2="2nd interview completed",$I2="3rd interview completed",$I2="Offer")'], fill=green_fill)
)
ws.conditional_formatting.add(
    f"A2:{last_col_letter}{max_row}",
    FormulaRule(formula=['$I2="Ghosted"'], fill=gray_fill)
)

# Conditional formatting for checkbox-style Yes/No columns
yes_fill = PatternFill("solid", fgColor="D9EAD3")  # light green
for col in [COL_REACHED, COL_RESPONDED, COL_USEFUL, COL_REFERRAL, COL_KEYWORDS_YN]:
    col_letter = get_column_letter(col)
    ws.conditional_formatting.add(
        f"{col_letter}2:{col_letter}{max_row}",
        FormulaRule(formula=[f'${col_letter}2="Yes"'], fill=yes_fill)
    )

# Make the Applications sheet a table (with filters)
table_ref = f"A1:{last_col_letter}{max_row}"
main_table = Table(displayName="tblApplications", ref=table_ref)
main_table_style = TableStyleInfo(
    name="TableStyleMedium2",
    showRowStripes=True,
    showFirstColumn=False,
    showLastColumn=False,
    showColumnStripes=False
)
main_table.tableStyleInfo = main_table_style
ws.add_table(main_table)

# "How to use" sidebar
how_col = get_column_letter(len(columns) + 2)  # leave one gap column
ws[f"{how_col}1"] = "How to use"
ws[f"{how_col}1"].font = Font(bold=True)
ws[f"{how_col}1"].fill = PatternFill("solid", fgColor="D9E1F2")
ws[f"{how_col}2"] = "Job Title dropdown pulls from Lists!A. Add new titles there to 'remember' them."
ws[f"{how_col}3"] = "Platform, Outcome & other dropdown lists are editable on the Lists sheet."
ws[f"{how_col}4"] = "Reached/Responded/Useful etc. are Yes/No dropdowns with green fill when set to Yes."
ws[f"{how_col}5"] = "Outcome colors: Rejection=red, Scheduled=yellow, Completed/Offer=green, Ghosted=gray."
ws.column_dimensions[how_col].width = 54
for r in range(2, 6):
    ws[f"{how_col}{r}"].alignment = left_wrap

# Save
out_path = r"C:\\Users\\Adnan\\atsxl\\data\\job_meta_analysis_template_v2.xlsx"
wb.save(out_path)

out_path
