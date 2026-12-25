import os
from datetime import date, datetime
import openpyxl as op
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FILENAME = "Student_Fee_Management.xlsx"

STUDENT_HEADERS = ["ROLLNO", "STUDENE_NAME", "CLASS", "CITY", "EMAIL", "PHONENO"]
RECORD_HEADERS = ["RECORD_NO"]
FEE_HEADERS = ["ROLLNO", "ACADEMIC_YEAR", "TOTAL_FEE", "DISCOUNT", "NET_FEE", "CREATED_ON"]
PAYMENT_HEADERS = ["PAYMENT_ID", "ROLLNO", "ACADEMIC_YEAR", "PAYMENT_DATE", "AMOUNT", "PAYMENT_MODE", "REFERENCE", "REMARKS"]
PAYMENT_INFO_HEADERS = ["PAYMENT_NO"]

WB = None


def pause():
    input("\nPress Enter to continue...")


def clear_screen():
    os.system("cls" if os.name == "nt" else "clear")


def setup_workbook():
    global WB
    if os.path.exists(FILENAME):
        WB = op.load_workbook(FILENAME)
    else:
        WB = op.Workbook()
        ws = WB.active
        ws.title = "Student_info"
        ws.append(STUDENT_HEADERS)
        record_ws = WB.create_sheet("RECORD_INFO")
        record_ws.append(RECORD_HEADERS)

    required_sheets = {
        "Student_info": STUDENT_HEADERS,
        "RECORD_INFO": RECORD_HEADERS,
        "Fee_Structure": FEE_HEADERS,
        "Fee_Payments": PAYMENT_HEADERS,
        "PAYMENT_INFO": PAYMENT_INFO_HEADERS,
    }

    for sheet_name, headers in required_sheets.items():
        if sheet_name not in WB.sheetnames:
            ws = WB.create_sheet(sheet_name)
            ws.append(headers)
        else:
            ws = WB[sheet_name]
            if ws.max_row == 1 and ws.max_column == 1 and ws.cell(1, 1).value is None:
                ws.delete_rows(1)
                ws.append(headers)
            elif ws.max_row == 0:
                ws.append(headers)

    for sheet_name in required_sheets:
        format_sheet(WB[sheet_name])
    WB.save(FILENAME)


def format_sheet(ws):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin_gray = Side(style="thin", color="D9E2F3")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=thin_gray)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for column_cells in ws.columns:
        values = [len(str(c.value)) for c in column_cells if c.value is not None]
        width = min(max(max(values, default=10) + 3, 14), 32)
        ws.column_dimensions[get_column_letter(column_cells[0].column)].width = width


def save_workbook():
    for name in ["Student_info", "RECORD_INFO", "Fee_Structure", "Fee_Payments", "PAYMENT_INFO"]:
        format_sheet(WB[name])
    WB.save(FILENAME)


def next_number(sheet_name, column=1, starting_number=1000):
    ws = WB[sheet_name]
    if ws.max_row < 2:
        return starting_number + 1
    values = [ws.cell(row=r, column=column).value for r in range(2, ws.max_row + 1)]
    numbers = []
    for value in values:
        try:
            numbers.append(int(value))
        except (TypeError, ValueError):
            continue
    return max(numbers, default=starting_number) + 1


def get_student(rollno):
    ws = WB["Student_info"]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0]).strip().upper() == rollno.strip().upper():
            return row
    return None


def get_fee_record(rollno, academic_year):
    ws = WB["Fee_Structure"]
    for row_num in range(2, ws.max_row + 1):
        row = [ws.cell(row_num, col).value for col in range(1, 7)]
        if (str(row[0]).strip().upper() == rollno.strip().upper()
                and str(row[1]).strip().lower() == academic_year.strip().lower()):
            return row_num, row
    return None, None


def total_paid(rollno, academic_year):
    ws = WB["Fee_Payments"]
    total = 0.0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if (str(row[1]).strip().upper() == rollno.strip().upper()
                and str(row[2]).strip().lower() == academic_year.strip().lower()):
            total += float(row[4] or 0)
    return total


def money(value):
    return f"Rs. {float(value):,.2f}"


def read_amount(prompt, minimum=0):
    while True:
        try:
            value = float(input(prompt).strip())
            if value < minimum:
                print(f"Enter an amount of at least {minimum}.")
                continue
            return round(value, 2)
        except ValueError:
            print("Please enter a valid number.")


def add_student():
    clear_screen()
    print("========== ADD STUDENT ==========")
    roll_number = "STUD" + str(next_number("RECORD_INFO"))
    print("Generated Roll Number:", roll_number)
    name = input("Student name: ").strip()
    student_class = input("Class/Course: ").strip()
    city = input("City: ").strip()
    email = input("Email: ").strip()
    phone = input("Phone number: ").strip()
    if not name or not student_class:
        print("Name and class are required. Student was not added.")
        return
    WB["Student_info"].append([roll_number, name, student_class, city, email, phone])
    WB["RECORD_INFO"].append([int(roll_number.replace("STUD", ""))])
    save_workbook()
    print("Student added successfully.")


def show_students():
    clear_screen()
    print("========== STUDENT LIST ==========")
    ws = WB["Student_info"]
    if ws.max_row < 2:
        print("No student records found.")
        return
    print(f"{'ROLL NO':<13}{'NAME':<24}{'CLASS':<18}{'CITY':<16}{'PHONE':<15}")
    print("-" * 86)
    for row in ws.iter_rows(min_row=2, values_only=True):
        print(f"{str(row[0]):<13}{str(row[1]):<24}{str(row[2]):<18}{str(row[3]):<16}{str(row[5]):<15}")


def set_fee_structure():
    clear_screen()
    print("========== SET / UPDATE FEE STRUCTURE ==========")
    rollno = input("Enter student roll number: ").strip().upper()
    student = get_student(rollno)
    if not student:
        print("Student not found. Please register the student first.")
        return
    year = input("Academic year (example 2026-27): ").strip()
    if not year:
        print("Academic year is required.")
        return
    total_fee = read_amount("Total fee: Rs. ")
    discount = read_amount("Discount (enter 0 if none): Rs. ")
    if discount > total_fee:
        print("Discount cannot be greater than total fee.")
        return
    net_fee = round(total_fee - discount, 2)

    row_num, old_record = get_fee_record(rollno, year)
    paid = total_paid(rollno, year)
    if net_fee < paid:
        print("New net fee cannot be less than the amount already paid:", money(paid))
        return
    values = [rollno, year, total_fee, discount, net_fee, date.today().isoformat()]
    ws = WB["Fee_Structure"]
    if row_num:
        confirm = input("Fee structure already exists. Update it? (Y/N): ").strip().upper()
        if confirm != "Y":
            print("Update cancelled.")
            return
        for col, value in enumerate(values, start=1):
            ws.cell(row_num, col).value = value
    else:
        ws.append(values)
    save_workbook()
    print("Fee structure saved successfully.")
    print("Student:", student[1], "| Net fee:", money(net_fee))


def create_receipt(payment_id, student, year, amount, payment_date, mode, reference, remarks, total_fee, discount, net_fee, paid_total):
    sheet_name = "Receipt_" + payment_id
    if sheet_name in WB.sheetnames:
        del WB[sheet_name]
    ws = WB.create_sheet(sheet_name)
    rows = [
        ["STUDENT FEE PAYMENT RECEIPT"],
        ["Payment ID", payment_id],
        ["Payment Date", payment_date],
        ["Student Roll Number", student[0]],
        ["Student Name", student[1]],
        ["Class", student[2]],
        ["Academic Year", year],
        ["Total Fee", total_fee],
        ["Discount", discount],
        ["Net Fee", net_fee],
        ["This Payment", amount],
        ["Payment Mode", mode],
        ["Reference", reference],
        ["Remarks", remarks],
        ["Total Paid Till Date", paid_total],
        ["Remaining Due", round(net_fee - paid_total, 2)],
        ["Thank you for your payment."],
    ]
    for row in rows:
        ws.append(row)
    ws.merge_cells("A1:B1")
    ws["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws["A1"].alignment = Alignment(horizontal="center")
    for r in range(2, ws.max_row):
        ws.cell(r, 1).font = Font(bold=True)
    ws.column_dimensions["A"].width = 27
    ws.column_dimensions["B"].width = 30
    for cell in ws[1]:
        cell.alignment = Alignment(horizontal="center")
    for r in [8, 9, 10, 11, 15, 16]:
        ws.cell(r, 2).number_format = '"Rs." #,##0.00'
    ws.sheet_view.showGridLines = False


def record_payment():
    clear_screen()
    print("========== RECORD FEE PAYMENT ==========")
    rollno = input("Enter student roll number: ").strip().upper()
    student = get_student(rollno)
    if not student:
        print("Student not found.")
        return
    year = input("Academic year: ").strip()
    row_num, fee = get_fee_record(rollno, year)
    if not fee:
        print("Fee structure not found. Set the fee structure first.")
        return
    total_fee, discount, net_fee = float(fee[2]), float(fee[3]), float(fee[4])
    already_paid = total_paid(rollno, year)
    due = round(net_fee - already_paid, 2)
    print("Student:", student[1])
    print("Net fee:", money(net_fee), "| Already paid:", money(already_paid), "| Due:", money(due))
    if due <= 0:
        print("No pending fee for this academic year.")
        return
    amount = read_amount("Payment amount: Rs. ", 0.01)
    if amount > due:
        print("Payment cannot exceed pending due of", money(due))
        return
    print("Payment modes: Cash / UPI / Bank Transfer / Card / Cheque")
    mode = input("Payment mode: ").strip().title()
    if not mode:
        print("Payment mode is required.")
        return
    reference = input("Transaction/reference number (optional): ").strip()
    remarks = input("Remarks (optional): ").strip()
    payment_no = next_number("PAYMENT_INFO")
    payment_id = "PAY" + str(payment_no)
    payment_date = date.today().isoformat()

    WB["Fee_Payments"].append([payment_id, rollno, year, payment_date, amount, mode, reference, remarks])
    WB["PAYMENT_INFO"].append([payment_no])
    new_paid = round(already_paid + amount, 2)
    create_receipt(payment_id, student, year, amount, payment_date, mode, reference, remarks,
                   total_fee, discount, net_fee, new_paid)
    save_workbook()
    print("\nPayment recorded successfully.")
    print("Payment ID:", payment_id)
    print("Remaining due:", money(net_fee - new_paid))
    print("Receipt saved in Excel sheet:", "Receipt_" + payment_id)


def fee_summary():
    clear_screen()
    print("========== STUDENT FEE SUMMARY ==========")
    rollno = input("Enter student roll number: ").strip().upper()
    student = get_student(rollno)
    if not student:
        print("Student not found.")
        return
    print("Student:", student[1], "| Class:", student[2])
    ws = WB["Fee_Structure"]
    found = False
    print("\nAcademic Year     Total Fee       Discount       Net Fee        Paid           Due")
    print("-" * 91)
    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0]).strip().upper() == rollno:
            found = True
            paid = total_paid(rollno, str(row[1]))
            due = float(row[4]) - paid
            print(f"{str(row[1]):<18}{money(row[2]):<16}{money(row[3]):<15}{money(row[4]):<15}{money(paid):<15}{money(due)}")
    if not found:
        print("No fee structure found for this student.")


def payment_history():
    clear_screen()
    print("========== PAYMENT HISTORY ==========")
    rollno = input("Enter student roll number: ").strip().upper()
    student = get_student(rollno)
    if not student:
        print("Student not found.")
        return
    print("Student:", student[1])
    ws = WB["Fee_Payments"]
    found = False
    print(f"\n{'PAYMENT ID':<14}{'YEAR':<14}{'DATE':<14}{'AMOUNT':<17}{'MODE':<18}{'REFERENCE'}")
    print("-" * 94)
    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[1]).strip().upper() == rollno:
            found = True
            print(f"{str(row[0]):<14}{str(row[2]):<14}{str(row[3]):<14}{money(row[4]):<17}{str(row[5]):<18}{str(row[6] or '')}")
    if not found:
        print("No payments found.")


def fee_report():
    clear_screen()
    print("========== FEE STATUS REPORT ==========")
    year_filter = input("Academic year (press Enter for all years): ").strip()
    ws = WB["Fee_Structure"]
    if ws.max_row < 2:
        print("No fee structures found.")
        return
    print(f"\n{'ROLL NO':<13}{'STUDENT NAME':<23}{'YEAR':<13}{'NET FEE':<16}{'PAID':<16}{'DUE':<16}{'STATUS'}")
    print("-" * 111)
    total_net = total_received = total_due = 0.0
    for fee in ws.iter_rows(min_row=2, values_only=True):
        rollno, year, net_fee = str(fee[0]), str(fee[1]), float(fee[4])
        if year_filter and year.lower() != year_filter.lower():
            continue
        student = get_student(rollno)
        if not student:
            continue
        paid = total_paid(rollno, year)
        due = round(net_fee - paid, 2)
        status = "PAID" if due == 0 else ("UNPAID" if paid == 0 else "PARTIAL")
        print(f"{rollno:<13}{str(student[1]):<23}{year:<13}{money(net_fee):<16}{money(paid):<16}{money(due):<16}{status}")
        total_net += net_fee
        total_received += paid
        total_due += due
    print("-" * 111)
    print("TOTAL FEE:", money(total_net), "| RECEIVED:", money(total_received), "| PENDING:", money(total_due))


def main_menu():
    while True:
        clear_screen()
        print("====================================================")
        print("             STUDENT FEE MANAGEMENT SYSTEM")
        print("====================================================")
        print("1.  Add New Student")
        print("2.  Show All Students")
        print("3.  Set / Update Student Fee Structure")
        print("4.  Record Fee Payment")
        print("5.  View Student Fee Summary")
        print("6.  View Student Payment History")
        print("7.  Generate Fee Status Report")
        print("8.  Exit")
        print("----------------------------------------------------")
        choice = input("Choose an option (1-8): ").strip()
        actions = {
            "1": add_student,
            "2": show_students,
            "3": set_fee_structure,
            "4": record_payment,
            "5": fee_summary,
            "6": payment_history,
            "7": fee_report,
        }
        if choice == "8":
            print("Thank you for using Student Fee Management System.")
            break
        action = actions.get(choice)
        if action:
            action()
        else:
            print("Invalid choice. Please select 1 to 8.")
        pause()


if __name__ == "__main__":
    setup_workbook()
    main_menu()
