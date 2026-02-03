from openpyxl import load_workbook
import os

# =========================================================
# FILES
# =========================================================
ledger_file = "excel_files/test_class.xlsx"
template_file = "excel_files/template.xlsx"
output_dir = "output"
os.makedirs(output_dir, exist_ok=True)

# =========================================================
# USER INPUT
# =========================================================
# class_name = input("Class name (e.g. Class 5): ")
# class_no = int(input("Class number (e.g. 5): "))
# teacher_name = input("Class teacher name: ")
# teacher_phone = input("Class teacher phone: ")
# theory_pass_percent = float(input("Theory pass percentage (e.g. 40): "))
# order = input("Symbol order (asc / desc): ").lower()

class_name = "Class 5"
class_no = 5
teacher_name  = "Meyan Adhikari"
teacher_phone = "9867647549"
theory_pass_percent = 35
order = "asc"

# =========================================================
# CONSTANTS
# =========================================================
SCHOOL_CODE = "056"
FM_ROW = 2
DATA_START = 4

# =========================================================
# GRADE SYSTEM
# =========================================================
def gpa_to_grade(gpa):
    if gpa >= 3.6: return "A+"
    if gpa >= 3.2: return "A"
    if gpa >= 2.8: return "B+"
    if gpa >= 2.4: return "B"
    if gpa >= 2.0: return "C+"
    if gpa >= 1.6: return "C"
    return "D"

grade_to_gpa = {
    "A+": 4.0, "A": 3.6, "B+": 3.2,
    "B": 2.8, "C+": 2.4, "C": 2.0, "D": 0.0
}

def remarks_from_gpa(gpa):
    if gpa >= 3.6: return "Outstanding"
    if gpa >= 3.2: return "Excellent"
    if gpa >= 2.8: return "Very Good"
    if gpa >= 2.4: return "Good"
    if gpa >= 2.0: return "Satisfactory"
    return "Needs Improvement"

# =========================================================
# LOAD LEDGER
# =========================================================
wb = load_workbook(ledger_file)
ws = wb.active
headers = [c.value for c in ws[1]]

subjects = {}
attendance_col = None

for idx, h in enumerate(headers):
    if not h:
        continue

    hl = h.lower()

    if "attendance" in hl:
        attendance_col = idx + 1
        continue

    parts = h.split()
    if len(parts) < 2:
        continue

    subject = parts[0]
    kind = parts[-1].lower()

    subjects.setdefault(subject, {})
    if "th" in kind:
        subjects[subject]["th"] = idx + 1
    elif "pr" in kind or "in" in kind:
        subjects[subject]["pr"] = idx + 1

# =========================================================
# STUDENTS
# =========================================================
student_rows = [
    r for r in range(DATA_START, ws.max_row + 1)
    if ws.cell(r, 1).value
]

total_students = len(student_rows)

rolls = range(1, total_students + 1) if order == "asc" else range(total_students, 0, -1)

def make_symbol(n):
    return f"{SCHOOL_CODE}{class_no:02d}{n:02d}"

# =========================================================
# PROCESS STUDENTS
# =========================================================
for row, roll in zip(student_rows, rolls):
    name = ws.cell(row, 1).value
    symbol = make_symbol(roll)

    student_fail = False
    subject_results = []
    subject_gpas = []

    for subject, cols in subjects.items():
        print(subject, cols)

        th_gpa = pr_gpa = None
        th_grade = pr_grade = None
        part_gpas = []

        # ---------------- THEORY ----------------
        if "th" in cols:
            th_col = cols["th"]
            th_fm = int(str(ws.cell(FM_ROW, th_col).value).split("/")[0])
            th_ob = ws.cell(row, th_col).value or 0
            th_pass = (theory_pass_percent / 100) * th_fm

            th_gpa = (th_ob / th_fm) * 4
            th_grade = gpa_to_grade(th_gpa)
            part_gpas.append(th_gpa)

            if th_ob < th_pass:
                student_fail = True

        # ---------------- PRACTICAL / INTERNAL ----------------
        if "pr" in cols:
            pr_col = cols["pr"]
            pr_fm = int(str(ws.cell(FM_ROW, pr_col).value).split("/")[0])
            pr_ob = ws.cell(row, pr_col).value or 0

            pr_gpa = (pr_ob / pr_fm) * 4
            pr_grade = gpa_to_grade(pr_gpa)
            part_gpas.append(pr_gpa)

            if pr_grade == "D":
                student_fail = True

        # ---------------- SUBJECT FINAL ----------------
        if not part_gpas:
            continue

        sub_gpa = sum(part_gpas) / len(part_gpas)
        sub_grade = gpa_to_grade(sub_gpa)

        subject_results.append(
            (subject, th_gpa, th_grade, pr_gpa, pr_grade, sub_grade)
        )
        subject_gpas.append(grade_to_gpa[sub_grade])

    # FINAL
    final_gpa = sum(subject_gpas) / len(subject_gpas)
    final_grade = gpa_to_grade(final_gpa)
    result = "FAIL" if student_fail else "PASS"
    remarks = remarks_from_gpa(final_gpa)

    attendance = ws.cell(row, attendance_col).value if attendance_col else ""

    # =====================================================
    # WRITE TEMPLATE
    # =====================================================
    tpl_wb = load_workbook(template_file)
    tpl_ws = tpl_wb.active

    tpl_ws["P9"] = f"{class_name}"
    tpl_ws["N9"] = name
    tpl_ws["R9"] = symbol
    tpl_ws["N38"] = teacher_name
    tpl_ws["N39"] = teacher_phone

    # SUBJECT TABLE
    start_row = 14
    sn = 1

    for subject, th_gpa, th_grade, pr_gpa, pr_grade, sub_grade in subject_results:
        
        # Check if this subject is failed
        subject_failed = (th_grade == "D" if th_grade else False) or (pr_grade == "D" if pr_grade else False)

        if th_gpa is not None:
            tpl_ws[f"L{start_row}"] = sn
            tpl_ws[f"M{start_row}"] = f"{subject.capitalize()} (TH)"
            tpl_ws[f"O{start_row}"] = 0 if th_grade == "D" else round(th_gpa, 2)
            tpl_ws[f"P{start_row}"] = 0 if th_grade == "D" else th_grade
            tpl_ws[f"Q{start_row}"] = 0 if subject_failed else sub_grade
            start_row += 1

        if pr_gpa is not None:
            tpl_ws[f"M{start_row}"] = f"{subject} (IN)"
            tpl_ws[f"O{start_row}"] = 0 if pr_grade == "D" else round(pr_gpa, 2)
            tpl_ws[f"P{start_row}"] = 0 if pr_grade == "D" else pr_grade
            start_row += 1

        sn += 1

    # FINAL
    tpl_ws["N34"] = round(final_gpa, 2) if "PASS" in result  else 0
    tpl_ws["N36"] = result
    tpl_ws["R14"] = remarks if "PASS" in result else "Failed"

    out_file = f"{output_dir}/{symbol}_{name.replace(' ', '_')}.xlsx"
    tpl_wb.save(out_file)

    print(f"✔ Generated: {out_file}")

print("\n✅ All grade sheets generated successfully.")
