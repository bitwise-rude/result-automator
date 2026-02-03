from openpyxl import load_workbook
from copy import copy

ledger_file = "excel_files/test_class.xlsx"
template_file = "test-class.xlsx"
output_dir = "output/"

class_name = input("Class name: ")
teacher_phone = input("Class teacher phone: ")
working_days = int(input("Total working days: "))

order = input("Remarks order (asc/desc): ").strip().lower()
assert order in ("asc", "desc")

base_symbol = "05605"   
symbol_start = 1       

ledger_wb = load_workbook(ledger_file)
ledger_ws = ledger_wb.active

headers = [cell.value for cell in ledger_ws[1]]

FM_ROW = 2
CREDIT_ROW = 3
DATA_START = 4

mark_columns = []
attendance_col = None

for idx, h in enumerate(headers):
    if h is None:
        continue
    h_low = h.lower()
    if "th" in h_low or "pr" in h_low:
        mark_columns.append(idx + 1)
    if "attendance" in h_low:
        attendance_col = idx + 1

# ---------------- HELPERS ----------------
def parse_marks(value):
    """Extract obtained marks"""
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        return value
    if "/" in str(value):
        return int(str(value).split("/")[0])
    return int(value)

def remark_from_percentage(p):
    if p >= 90:
        return "Outstanding"
    elif p >= 80:
        return "Excellent"
    elif p >= 70:
        return "Very Good"
    elif p >= 60:
        return "Good"
    elif p >= 50:
        return "Satisfactory"
    else:
        return "Needs Improvement"

symbol_counter = symbol_start

for row in range(DATA_START, ledger_ws.max_row + 1):
    name = ledger_ws.cell(row=row, column=1).value
    if not name:
        continue

    symbol = f"{base_symbol}{symbol_counter:02d}"
    symbol_counter += 1

    total = 0
    full_total = 0
    failed = False

    marks = []

    for col in mark_columns:
        fm_val = ledger_ws.cell(row=FM_ROW, column=col).value
        st_val = ledger_ws.cell(row=row, column=col).value

        fm = int(str(fm_val).split("/")[0])
        pm = int(str(fm_val).split("/")[1])

        obtained = parse_marks(st_val)

        if obtained < pm:
            failed = True

        total += obtained
        full_total += fm
        marks.append(obtained)

    percent = (total / full_total) * 100
    result = "FAIL" if failed else "PASS"
    remark = remark_from_percentage(percent)

    tpl_wb = load_workbook(template_file)
    tpl_ws = tpl_wb.active

    tpl_ws["B2"] = class_name
    tpl_ws["B3"] = teacher_phone
    tpl_ws["F2"] = name
    tpl_ws["F3"] = symbol

    tpl_ws["B5"] = working_days

    start_row = 10
    for i, mark in enumerate(marks):
        tpl_ws.cell(row=start_row + i, column=4).value = mark

    tpl_ws["E20"] = total
    tpl_ws["E21"] = f"{percent:.2f}%"
    tpl_ws["E22"] = result
    tpl_ws["E23"] = remark

    safe_name = name.replace(" ", "_")
    out_file = f"{output_dir}{symbol}_{safe_name}.xlsx"
    tpl_wb.save(out_file)

    print(f"Generated: {out_file}")

print(" All gradesheets generated.")

