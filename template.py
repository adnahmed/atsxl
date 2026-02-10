from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.table import Table, TableStyleInfo

# --- Workbook setup ---
wb = Workbook()
ws = wb.active
ws.title = "Applications"
lists = wb.create_sheet("Lists")

# Re-ordered columns (core workflow first, then outreach, then diagnostics, then notes)
columns = [
    ("Job Title", 28),
    ("Company", 24),
    ("Platform", 18),
    ("Job Link", 44),
    ("Posted Date (optional)", 18),
    ("Posting Age (days)", 18),
    ("Applied Date", 14),
    ("Outcome / Status", 22),
    ("Next Step / Follow-up Date", 22),
    ("Follow-up Count", 16),
    ("Reached Manager", 16),
    ("Manager Responded", 18),
    ("Manager Response Useful", 22),
    ("Recruiter Contact", 24),
    ("Referral / Warm Intro", 20),
    ("Resume Version", 16),
    ("Cover Letter Used", 18),
    ("Resume/ATS Match", 18),
    ("Tech Stack Match", 18),
    ("Keywords Matched", 16),
    ("Keywords Match Count", 20),
    ("Role Fit Score (1-5)", 18),
    ("Seniority Match", 16),
    ("Location / Remote Fit", 20),
    ("Salary Match", 14),
    ("Visa / Location Constraint", 26),
    ("Manager Notes", 38),
]

# Styling
header_fill = PatternFill("solid", fgColor="1F4E79")
header_font = Font(color="FFFFFF", bold=True)
center = Alignment(vertical="center", horizontal="center", wrap_text=True)
left_wrap = Alignment(vertical="top", horizontal="left", wrap_text=True)

# Headers + widths
for col_idx, (name, width) in enumerate(columns, start=1):
    cell = ws.cell(row=1, column=col_idx, value=name)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = center
    ws.column_dimensions[get_column_letter(col_idx)].width = width

ws.freeze_panes = "A2"
ws.row_dimensions[1].height = 32

# Lists sheet headers
list_headers = [
    "JobTitles",
    "Platforms",
    "YesNo",
    "Outcomes",
    "ATSMatch",
    "TechStackMatch",
    "RoleFit",
    "ResumeVersions",
    "SeniorityMatch",
    "LocationFit",
    "SalaryMatch",
    "VisaFlags",
]
for col_idx, h in enumerate(list_headers, start=1):
    c = lists.cell(row=1, column=col_idx, value=h)
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E1F2")
    c.alignment = center

# Defaults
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
ats_match = ["Unknown", "Low", "Medium", "High"]
tech_stack_match = ["Unknown", "Low", "Medium", "High"]
rolefit = [1, 2, 3, 4, 5]
resume_versions = ["A", "B", "C"]
seniority = ["Under", "Match", "Over"]
location_fit = [
    "Remote",
    "Hybrid",
    "Onsite",
    "Relocation OK",
    "Not compatible",
    "Unknown",
]
salary_match = ["Yes", "No", "Not listed", "Unknown"]
visa_flags = [
    "None",
    "Visa required",
    "Sponsorship needed",
    "Location restricted",
    "Security clearance required",
    "Other",
    "Unknown",
]


def write_list(col, values, start_row=2):
    for i, v in enumerate(values, start=start_row):
        lists.cell(row=i, column=col, value=v)


# Job titles: user-managed list
lists["A2"] = "(Add job titles below to populate Job Title dropdown)"
lists["A2"].font = Font(color="808080", italic=True)

write_list(2, platforms)
write_list(3, yesno)
write_list(4, outcomes)
write_list(5, ats_match)
write_list(6, tech_stack_match)
write_list(7, rolefit)
write_list(8, resume_versions)
write_list(9, seniority)
write_list(10, location_fit)
write_list(11, salary_match)
write_list(12, visa_flags)

# Lists widths
for col_letter, w in {
    "A": 50,
    "B": 26,
    "C": 12,
    "D": 28,
    "E": 14,
    "F": 18,
    "G": 10,
    "H": 18,
    "I": 18,
    "J": 22,
    "K": 16,
    "L": 30,
}.items():
    lists.column_dimensions[col_letter].width = w


# Tables for Lists
def add_table(ws_, ref, name):
    tab = Table(displayName=name, ref=ref)
    style = TableStyleInfo(
        name="TableStyleMedium9", showRowStripes=True, showColumnStripes=False
    )
    tab.tableStyleInfo = style
    ws_.add_table(tab)


add_table(lists, "A1:A500", "tblJobTitles")
add_table(lists, "B1:B100", "tblPlatforms")
add_table(lists, "C1:C10", "tblYesNo")
add_table(lists, "D1:D200", "tblOutcomes")
add_table(lists, "E1:E20", "tblATSMatch")
add_table(lists, "F1:F20", "tblTechStackMatch")
add_table(lists, "G1:G10", "tblRoleFit")
add_table(lists, "H1:H50", "tblResumeVer")
add_table(lists, "I1:I20", "tblSeniority")
add_table(lists, "J1:J50", "tblLocationFit")
add_table(lists, "K1:K20", "tblSalaryMatch")
add_table(lists, "L1:L50", "tblVisaFlags")

# Data validations
dv_job = DataValidation(type="list", formula1="=Lists!$A$3:$A$500", allow_blank=True)
dv_platform = DataValidation(
    type="list", formula1="=Lists!$B$2:$B$100", allow_blank=True
)
dv_yesno = DataValidation(type="list", formula1="=Lists!$C$2:$C$10", allow_blank=True)
dv_outcome = DataValidation(
    type="list", formula1="=Lists!$D$2:$D$200", allow_blank=True
)
dv_ats = DataValidation(type="list", formula1="=Lists!$E$2:$E$20", allow_blank=True)
dv_stack = DataValidation(type="list", formula1="=Lists!$F$2:$F$20", allow_blank=True)
dv_rolefit = DataValidation(type="list", formula1="=Lists!$G$2:$G$10", allow_blank=True)
dv_resume = DataValidation(type="list", formula1="=Lists!$H$2:$H$50", allow_blank=True)
dv_seniority = DataValidation(
    type="list", formula1="=Lists!$I$2:$I$20", allow_blank=True
)
dv_location = DataValidation(
    type="list", formula1="=Lists!$J$2:$J$50", allow_blank=True
)
dv_salary = DataValidation(type="list", formula1="=Lists!$K$2:$K$20", allow_blank=True)
dv_visa = DataValidation(type="list", formula1="=Lists!$L$2:$L$50", allow_blank=True)

for dv in [
    dv_job,
    dv_platform,
    dv_yesno,
    dv_outcome,
    dv_ats,
    dv_stack,
    dv_rolefit,
    dv_resume,
    dv_seniority,
    dv_location,
    dv_salary,
    dv_visa,
]:
    ws.add_data_validation(dv)

# Column indexes after reorder (1-based)
COL_JOB = 1
COL_PLATFORM = 3
COL_POSTED = 5
COL_POST_AGE = 6
COL_APPLIED = 7
COL_OUTCOME = 8
COL_NEXT = 9
COL_FU_COUNT = 10
COL_REACHED = 11
COL_RESPONDED = 12
COL_USEFUL = 13
COL_REFERRAL = 15
COL_RESUME = 16
COL_COVER = 17
COL_ATS = 18
COL_STACK = 19
COL_KEYWORDS_YN = 20
COL_KEYWORDS_COUNT = 21
COL_ROLEFIT = 22
COL_SENIORITY = 23
COL_LOCATION = 24
COL_SALARY = 25
COL_VISA = 26

max_row = 1500

# Apply validations
dv_job.add(f"{get_column_letter(COL_JOB)}2:{get_column_letter(COL_JOB)}{max_row}")
dv_platform.add(
    f"{get_column_letter(COL_PLATFORM)}2:{get_column_letter(COL_PLATFORM)}{max_row}"
)
dv_outcome.add(
    f"{get_column_letter(COL_OUTCOME)}2:{get_column_letter(COL_OUTCOME)}{max_row}"
)
dv_yesno.add(
    f"{get_column_letter(COL_REACHED)}2:{get_column_letter(COL_USEFUL)}{max_row}"
)
dv_yesno.add(
    f"{get_column_letter(COL_REFERRAL)}2:{get_column_letter(COL_REFERRAL)}{max_row}"
)
dv_resume.add(
    f"{get_column_letter(COL_RESUME)}2:{get_column_letter(COL_RESUME)}{max_row}"
)
dv_yesno.add(f"{get_column_letter(COL_COVER)}2:{get_column_letter(COL_COVER)}{max_row}")
dv_ats.add(f"{get_column_letter(COL_ATS)}2:{get_column_letter(COL_ATS)}{max_row}")
dv_stack.add(f"{get_column_letter(COL_STACK)}2:{get_column_letter(COL_STACK)}{max_row}")
dv_yesno.add(
    f"{get_column_letter(COL_KEYWORDS_YN)}2:{get_column_letter(COL_KEYWORDS_YN)}{max_row}"
)
dv_rolefit.add(
    f"{get_column_letter(COL_ROLEFIT)}2:{get_column_letter(COL_ROLEFIT)}{max_row}"
)
dv_seniority.add(
    f"{get_column_letter(COL_SENIORITY)}2:{get_column_letter(COL_SENIORITY)}{max_row}"
)
dv_location.add(
    f"{get_column_letter(COL_LOCATION)}2:{get_column_letter(COL_LOCATION)}{max_row}"
)
dv_salary.add(
    f"{get_column_letter(COL_SALARY)}2:{get_column_letter(COL_SALARY)}{max_row}"
)
dv_visa.add(f"{get_column_letter(COL_VISA)}2:{get_column_letter(COL_VISA)}{max_row}")

# Formats + formulas
date_fmt = "yyyy-mm-dd"
for r in range(2, max_row + 1):
    ws.cell(row=r, column=COL_POSTED).number_format = date_fmt
    ws.cell(row=r, column=COL_APPLIED).number_format = date_fmt
    ws.cell(row=r, column=COL_NEXT).number_format = date_fmt

    posted_cell = f"{get_column_letter(COL_POSTED)}{r}"
    age_cell = ws.cell(row=r, column=COL_POST_AGE)
    age_cell.value = f'=IF({posted_cell}="", "", TODAY()-{posted_cell})'
    age_cell.number_format = "0"

    ws.cell(row=r, column=COL_FU_COUNT).number_format = "0"
    ws.cell(row=r, column=COL_KEYWORDS_COUNT).number_format = "0"

    for c in range(1, len(columns) + 1):
        ws.cell(row=r, column=c).alignment = left_wrap

# Conditional formatting
red_fill = PatternFill("solid", fgColor="F8CBAD")
yellow_fill = PatternFill("solid", fgColor="FFF2CC")
green_fill = PatternFill("solid", fgColor="C6E0B4")
gray_fill = PatternFill("solid", fgColor="E7E6E6")

last_col_letter = get_column_letter(len(columns))
data_range = f"A2:{last_col_letter}{max_row}"

ws.conditional_formatting.add(
    data_range,
    FormulaRule(
        formula=[f'${get_column_letter(COL_OUTCOME)}2="Rejection email"'], fill=red_fill
    ),
)
ws.conditional_formatting.add(
    data_range,
    FormulaRule(
        formula=[
            f'OR(${get_column_letter(COL_OUTCOME)}2="Interview scheduled",'
            f'${get_column_letter(COL_OUTCOME)}2="2nd interview scheduled",'
            f'${get_column_letter(COL_OUTCOME)}2="3rd interview scheduled")'
        ],
        fill=yellow_fill,
    ),
)
ws.conditional_formatting.add(
    data_range,
    FormulaRule(
        formula=[
            f'OR(${get_column_letter(COL_OUTCOME)}2="Interview completed",'
            f'${get_column_letter(COL_OUTCOME)}2="2nd interview completed",'
            f'${get_column_letter(COL_OUTCOME)}2="3rd interview completed",'
            f'${get_column_letter(COL_OUTCOME)}2="Offer")'
        ],
        fill=green_fill,
    ),
)
ws.conditional_formatting.add(
    data_range,
    FormulaRule(
        formula=[f'${get_column_letter(COL_OUTCOME)}2="Ghosted"'], fill=gray_fill
    ),
)

yes_fill = PatternFill("solid", fgColor="D9EAD3")
for col in [
    COL_REACHED,
    COL_RESPONDED,
    COL_USEFUL,
    COL_REFERRAL,
    COL_COVER,
    COL_KEYWORDS_YN,
]:
    col_letter = get_column_letter(col)
    ws.conditional_formatting.add(
        f"{col_letter}2:{col_letter}{max_row}",
        FormulaRule(formula=[f'${col_letter}2="Yes"'], fill=yes_fill),
    )

# Applications table
table_ref = f"A1:{last_col_letter}{max_row}"
main_table = Table(displayName="tblApplications", ref=table_ref)
main_table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2", showRowStripes=True
)
ws.add_table(main_table)

# How-to notes
how_col = get_column_letter(len(columns) + 2)
ws[f"{how_col}1"] = "How to use"
ws[f"{how_col}1"].font = Font(bold=True)
ws[f"{how_col}1"].fill = PatternFill("solid", fgColor="D9E1F2")
ws[f"{how_col}2"] = (
    "Job Title dropdown pulls from Lists!A. Add new titles there to 'remember' them."
)
ws[f"{how_col}3"] = (
    "Platform / Outcome / other dropdown lists live on the Lists sheet (editable)."
)
ws[f"{how_col}4"] = "Yes/No fields show green fill when set to Yes."
ws[f"{how_col}5"] = (
    "Outcome row colors: Rejection=red, Scheduled=yellow, Completed/Offer=green, Ghosted=gray."
)
ws.column_dimensions[how_col].width = 58
for r in range(2, 6):
    ws[f"{how_col}{r}"].alignment = left_wrap

# --- Save ---
out_path = r"C:\\Users\\Adnan\\atsxl\\data\\job_meta_analysis_template_v2.xlsx"
wb.save(out_path)
out_path
