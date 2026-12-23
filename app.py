import os
from dotenv import load_dotenv

load_dotenv()
from flask import (
    Flask, render_template, request,
    redirect, url_for, send_file
)
from io import BytesIO
from datetime import date
import calendar
import mysql.connector

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment


app = Flask(__name__)


# --------------------------------------------------
# DATABASE CONNECTION
# --------------------------------------------------

def get_db_connection():
    return mysql.connector.connect(
        host=os.getenv("DB_HOST", "localhost"),
        user=os.getenv("DB_USER", "root"),
        password=os.getenv("DB_PASSWORD"),
        database=os.getenv("DB_NAME", "mess_management")
    )

# --------------------------------------------------
# COMMON HELPER: SELECT MONTHLY STUDENT BILLS
# --------------------------------------------------

def get_monthly_bills(cursor, month, year):
    query = """
        SELECT
            s.id,
            s.name,
            s.roll,
            s.enrollment_number,
            s.mess_number,
            COALESCE(m.breakfast_count, 0) AS breakfast_count,
            COALESCE(m.lunch_count, 0) AS lunch_count,
            COALESCE(m.dinner_count, 0) AS dinner_count,
            COALESCE(p.total_paid, 0) AS total_paid
        FROM students s

        LEFT JOIN (
            SELECT
                student_id,
                SUM(breakfast) AS breakfast_count,
                SUM(lunch) AS lunch_count,
                SUM(dinner) AS dinner_count
            FROM meals
            WHERE MONTH(meal_date) = %s
              AND YEAR(meal_date) = %s
            GROUP BY student_id
        ) m ON s.id = m.student_id

        LEFT JOIN (
            SELECT
                student_id,
                SUM(amount) AS total_paid
            FROM payments
            WHERE MONTH(bill_month) = %s
              AND YEAR(bill_month) = %s
            GROUP BY student_id
        ) p ON s.id = p.student_id

        ORDER BY s.name
    """

    cursor.execute(
        query,
        (month, year, month, year)
    )

    bills = cursor.fetchall()
    for student in bills:

        # Meal counts
        student["breakfast_count"] = int(student["breakfast_count"] or 0)
        student["lunch_count"] = int(student["lunch_count"] or 0)
        student["dinner_count"] = int(student["dinner_count"] or 0)

        # Meal charges
        student["breakfast_charge"] = student["breakfast_count"] * 30
        student["lunch_charge"] = student["lunch_count"] * 40
        student["dinner_charge"] = student["dinner_count"] * 50

        # Total bill
        student["total_bill"] = float(
            student["breakfast_charge"]
            + student["lunch_charge"]
            + student["dinner_charge"]
        )

        # Total paid
        student["total_paid"] = float(student["total_paid"] or 0)

        # Remaining balance
        student["remaining_balance"] = (
            student["total_bill"] - student["total_paid"]
        )

        # Payment status
        if student["remaining_balance"] <= 0:
            student["status"] = "Paid"
        elif student["total_paid"] > 0:
            student["status"] = "Partial"
        else:
            student["status"] = "Pending"

    return bills






# --------------------------------------------------
# DASHBOARD
# --------------------------------------------------

@app.route("/")
def home():
    db = get_db_connection()

    try:
        cursor = db.cursor()

        cursor.execute("SELECT COUNT(*) FROM students")
        total_students = cursor.fetchone()[0]

        cursor.execute("""
            SELECT
                COALESCE(SUM(
                    COALESCE(breakfast, 0) +
                    COALESCE(lunch, 0) +
                    COALESCE(dinner, 0)
                ), 0)
            FROM meals
            WHERE meal_date = CURDATE()
        """)
        today_meals = cursor.fetchone()[0] or 0

        cursor.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM payments
        """)
        total_payments = cursor.fetchone()[0] or 0

        cursor.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM expenses
        """)
        total_expenses = cursor.fetchone()[0] or 0

        cursor.execute("""
            SELECT MONTH(bill_month), SUM(amount)
            FROM payments
            WHERE YEAR(bill_month) = YEAR(CURDATE())
            GROUP BY MONTH(bill_month)
            ORDER BY MONTH(bill_month)
        """)

        monthly_collections = [0] * 12

        for month, amount in cursor.fetchall():
            monthly_collections[month - 1] = float(amount or 0)

        cursor.close()

    finally:
        db.close()

    return render_template(
        "index.html",
        total_students=total_students,
        total_payments=total_payments,
        total_expenses=total_expenses,
        today_meals=today_meals,
        monthly_collections=monthly_collections
    )


# --------------------------------------------------
# MONTHLY MEALS REPORT
# --------------------------------------------------

@app.route("/meals-report")
def meals_report():
    month = request.args.get("month", type=int)
    year = request.args.get("year", type=int)

    today = date.today()
    month = month or today.month
    year = year or today.year

    db = get_db_connection()

    try:
        cursor = db.cursor()

        cursor.execute("""
            SELECT
                COALESCE(SUM(breakfast), 0),
                COALESCE(SUM(lunch), 0),
                COALESCE(SUM(dinner), 0)
            FROM meals
            WHERE MONTH(meal_date) = %s
              AND YEAR(meal_date) = %s
        """, (month, year))

        result = cursor.fetchone()

        breakfast, lunch, dinner = result
        total_meals = breakfast + lunch + dinner

        cursor.close()

    finally:
        db.close()

    return render_template(
        "meals_report.html",
        breakfast=breakfast,
        lunch=lunch,
        dinner=dinner,
        total_meals=total_meals,
        selected_month=month,
        selected_year=year
    )


# --------------------------------------------------
# STUDENT-WISE MEALS REPORT
# --------------------------------------------------

@app.route("/student-meals-report")
def student_meals_report():
    today = date.today()

    month = request.args.get("month", type=int) or today.month
    year = request.args.get("year", type=int) or today.year

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        cursor.execute("""
            SELECT
                s.id,
                s.name,
                s.roll,
                s.enrollment_number,
                s.mess_number,
                COALESCE(SUM(COALESCE(m.breakfast, 0)), 0) AS breakfast,
                COALESCE(SUM(COALESCE(m.lunch, 0)), 0) AS lunch,
                COALESCE(SUM(COALESCE(m.dinner, 0)), 0) AS dinner,
                COALESCE(
                    SUM(
                        COALESCE(m.breakfast, 0) +
                        COALESCE(m.lunch, 0) +
                        COALESCE(m.dinner, 0)
                    ), 0
                ) AS total_meals
            FROM students s
            LEFT JOIN meals m
                ON s.id = m.student_id
                AND MONTH(m.meal_date) = %s
                AND YEAR(m.meal_date) = %s
            GROUP BY
                s.id, s.name, s.roll,
                s.enrollment_number, s.mess_number
            ORDER BY s.name
        """, (month, year))

        students = cursor.fetchall()
        cursor.close()

    finally:
        db.close()

    return render_template(
        "student_meals_report.html",
        students=students,
        selected_month=month,
        selected_year=year
    )


# --------------------------------------------------
# ADD AND VIEW STUDENTS
# --------------------------------------------------

@app.route("/students", methods=["GET", "POST"])
def student_management():
    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        if request.method == "POST":
            name = request.form["name"]

            # Separate fields: Roll, Enrollment and Mess Number
            roll = request.form.get("roll", "").strip()
            enrollment_number = request.form["enrollment_number"].strip()
            mess_number = request.form["mess_number"].strip()

            room = request.form["room"]
            fee = request.form["fee"]

            cursor.execute("""
                INSERT INTO students
                (name, roll, enrollment_number, mess_number, room, fee)
                VALUES (%s, %s, %s, %s, %s, %s)
            """, (
                name, roll, enrollment_number,
                mess_number, room, fee
            ))

            db.commit()
            return redirect(url_for("student_management"))

        cursor.execute("SELECT * FROM students ORDER BY id DESC")
        students = cursor.fetchall()

    finally:
        db.close()

    return render_template(
        "students.html",
        students=students
    )


# --------------------------------------------------
# EDIT STUDENT
# --------------------------------------------------

@app.route("/edit/<int:student_id>", methods=["GET", "POST"])
def edit_student(student_id):
    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        if request.method == "POST":
            name = request.form["name"]

            roll = request.form.get("roll", "").strip()
            enrollment_number = request.form["enrollment_number"].strip()
            mess_number = request.form["mess_number"].strip()

            room = request.form["room"]
            fee = request.form["fee"]

            cursor.execute("""
                UPDATE students
                SET
                    name = %s,
                    roll = %s,
                    enrollment_number = %s,
                    mess_number = %s,
                    room = %s,
                    fee = %s
                WHERE id = %s
            """, (
                name, roll, enrollment_number,
                mess_number, room, fee, student_id
            ))

            db.commit()
            return redirect(url_for("student_management"))

        cursor.execute(
            "SELECT * FROM students WHERE id = %s",
            (student_id,)
        )

        student = cursor.fetchone()

    finally:
        db.close()

    if student is None:
        return redirect(url_for("student_management"))

    return render_template(
        "edit_student.html",
        student=student
    )


# --------------------------------------------------
# DELETE STUDENT
# --------------------------------------------------

@app.route("/delete/<int:student_id>")
def delete_student(student_id):
    db = get_db_connection()

    try:
        cursor = db.cursor()

        cursor.execute(
            "DELETE FROM students WHERE id = %s",
            (student_id,)
        )

        db.commit()
        cursor.close()

    finally:
        db.close()

    return redirect(url_for("student_management"))


# --------------------------------------------------
# MEALS MODULE
# --------------------------------------------------

@app.route("/meals", methods=["GET", "POST"])
def meals():
    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        if request.method == "POST":
            selected_date = request.form["meal_date"]

            cursor.execute("SELECT id FROM students")
            students = cursor.fetchall()

            for student in students:
                student_id = student["id"]

                breakfast = int(
                    request.form.get(f"breakfast_{student_id}") == "1"
                )
                lunch = int(
                    request.form.get(f"lunch_{student_id}") == "1"
                )
                dinner = int(
                    request.form.get(f"dinner_{student_id}") == "1"
                )

                cursor.execute("""
                    INSERT INTO meals
                    (student_id, meal_date, breakfast, lunch, dinner)
                    VALUES (%s, %s, %s, %s, %s)
                    ON DUPLICATE KEY UPDATE
                        breakfast = VALUES(breakfast),
                        lunch = VALUES(lunch),
                        dinner = VALUES(dinner)
                """, (
                    student_id, selected_date,
                    breakfast, lunch, dinner
                ))

            db.commit()

            return redirect(url_for(
                "meals",
                meal_date=selected_date
            ))

        selected_date = request.args.get(
            "meal_date",
            date.today().isoformat()
        )

        cursor.execute("""
            SELECT
                s.id,
                s.name,
                s.roll,
                s.enrollment_number,
                s.mess_number,
                COALESCE(m.breakfast, 0) AS breakfast,
                COALESCE(m.lunch, 0) AS lunch,
                COALESCE(m.dinner, 0) AS dinner
            FROM students s
            LEFT JOIN meals m
                ON s.id = m.student_id
                AND m.meal_date = %s
            ORDER BY s.id
        """, (selected_date,))

        students = cursor.fetchall()

    finally:
        db.close()

    return render_template(
        "meals.html",
        students=students,
        selected_date=selected_date
    )


# --------------------------------------------------
# MONTHLY MESS BILL
# --------------------------------------------------

@app.route("/monthly-bill")
def monthly_bill():
    today = date.today()

    selected_month = request.args.get("month", today.month, type=int)
    selected_year = request.args.get("year", today.year, type=int)

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        cursor.execute("""
            SELECT
                s.id,
                s.name,
                s.roll,
                s.enrollment_number,
                s.mess_number,
                COALESCE(SUM(m.breakfast), 0) AS breakfast_count,
                COALESCE(SUM(m.lunch), 0) AS lunch_count,
                COALESCE(SUM(m.dinner), 0) AS dinner_count
            FROM students s
            LEFT JOIN meals m
                ON s.id = m.student_id
                AND MONTH(m.meal_date) = %s
                AND YEAR(m.meal_date) = %s
            GROUP BY
                s.id, s.name, s.roll,
                s.enrollment_number, s.mess_number
            ORDER BY s.id
        """, (selected_month, selected_year))

        bills = cursor.fetchall()

        for student in bills:
            student["breakfast_charge"] = student["breakfast_count"] * 30
            student["lunch_charge"] = student["lunch_count"] * 40
            student["dinner_charge"] = student["dinner_count"] * 50

            student["total_bill"] = (
                student["breakfast_charge"]
                + student["lunch_charge"]
                + student["dinner_charge"]
            )

    finally:
        db.close()

    return render_template(
        "monthly_bill.html",
        bills=bills,
        selected_month=selected_month,
        selected_year=selected_year,
        month_names=list(calendar.month_name)
    )


# --------------------------------------------------
# PAYMENTS
# --------------------------------------------------

@app.route("/payments", methods=["GET", "POST"])
def payments():
    today = date.today()

    selected_month = request.values.get(
        "month", today.month, type=int
    )
    selected_year = request.values.get(
        "year", today.year, type=int
    )

    bill_month = f"{selected_year}-{selected_month:02d}-01"

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        if request.method == "POST":
            try:
                student_id = int(request.form["student_id"])
                amount = float(request.form["amount"])
                payment_date = request.form["payment_date"]
                payment_method = request.form["payment_method"]
                note = request.form.get("note", "").strip()

                if amount <= 0:
                    raise ValueError

                cursor.execute(
                    "SELECT id FROM students WHERE id = %s",
                    (student_id,)
                )

                if cursor.fetchone() is None:
                    raise ValueError

                cursor.execute("""
                    INSERT INTO payments
                    (
                        student_id, bill_month, amount,
                        payment_date, payment_method, note
                    )
                    VALUES (%s, %s, %s, %s, %s, %s)
                """, (
                    student_id, bill_month, amount,
                    payment_date, payment_method, note
                ))

                db.commit()

            except (ValueError, KeyError):
                db.rollback()
                return "Invalid payment details. Please check the form."

            return redirect(url_for(
                "payments",
                month=selected_month,
                year=selected_year
            ))

        bills = get_monthly_bills(
            cursor,
            selected_month,
            selected_year
        )

    finally:
        db.close()

    return render_template(
        "payments.html",
        bills=bills,
        selected_month=selected_month,
        selected_year=selected_year,
        month_names=list(calendar.month_name),
        today=today.isoformat()
    )


# --------------------------------------------------
# STUDENT-WISE BILL REPORT
# --------------------------------------------------

@app.route("/student-bill-report")
def student_bill_report():
    today = date.today()

    selected_month = request.args.get("month", today.month, type=int)
    selected_year = request.args.get("year", today.year, type=int)

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        bills = get_monthly_bills(
            cursor,
            selected_month,
            selected_year
        )

    finally:
        db.close()

    return render_template(
        "student_bill_report.html",
        bills=bills,
        selected_month=selected_month,
        selected_year=selected_year
    )


# --------------------------------------------------
# STUDENT BILL PDF DOWNLOAD
# --------------------------------------------------

@app.route("/download-student-bill-pdf")
def download_student_bill_pdf():
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.platypus import (
        SimpleDocTemplate, Table, TableStyle,
        Paragraph, Spacer
    )
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm

    today = date.today()

    selected_month = request.args.get("month", today.month, type=int)
    selected_year = request.args.get("year", today.year, type=int)

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        bills = get_monthly_bills(
            cursor,
            selected_month,
            selected_year
        )

    finally:
        db.close()

    buffer = BytesIO()

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        rightMargin=8 * mm,
        leftMargin=8 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm
    )

    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph(
        "Smart Mess Management System",
        styles["Title"]
    ))

    elements.append(Paragraph(
        f"Student-wise Monthly Bill Report - {selected_month}/{selected_year}",
        styles["Heading2"]
    ))

    elements.append(Spacer(1, 12))

    data = [[
        "Student", "Roll No.", "Breakfast",
        "Lunch", "Dinner", "Total Bill",
        "Paid", "Pending", "Status"
    ]]

    # FIXED: All calculations and append are inside the loop.
    for student in bills:
        total_bill = float(student["total_bill"])
        total_paid = float(student["total_paid"])
        remaining = max(total_bill - total_paid, 0)

        data.append([
            str(student["name"]),
            str(student["roll"] or "-"),
            f"Rs. {student['breakfast_charge']}",
            f"Rs. {student['lunch_charge']}",
            f"Rs. {student['dinner_charge']}",
            f"Rs. {total_bill:.2f}",
            f"Rs. {total_paid:.2f}",
            f"Rs. {remaining:.2f}",
            student["status"]
        ])

    if not bills:
        data.append(["No students found"] + [""] * 8)

    table = Table(
        data,
        repeatRows=1,
        colWidths=[
            38 * mm, 22 * mm, 25 * mm,
            20 * mm, 20 * mm, 25 * mm,
            22 * mm, 25 * mm, 20 * mm
        ]
    )

    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1d3557")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor("#edf2f4")])
    ]))

    elements.append(table)
    pdf.build(elements)

    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Student_Bill_Report_{selected_month}_{selected_year}.pdf",
        mimetype="application/pdf"
    )


# --------------------------------------------------
# STUDENT BILL EXCEL DOWNLOAD
# --------------------------------------------------

@app.route("/download-student-bill-excel")
def download_student_bill_excel():
    today = date.today()

    selected_month = request.args.get("month", today.month, type=int)
    selected_year = request.args.get("year", today.year, type=int)

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        bills = get_monthly_bills(
            cursor,
            selected_month,
            selected_year
        )

    finally:
        db.close()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Student Bill Report"

    sheet.append([
        "Student Name",
        "Roll No",
        "Enrollment No",
        "Mess No",
        "Breakfast",
        "Lunch",
        "Dinner",
        "Total Bill",
        "Paid",
        "Pending",
        "Status"
    ])

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1D3557"
    )

    header_font = Font(
        bold=True,
        color="FFFFFF",
        size=11
    )

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    sheet.row_dimensions[1].height = 25

    for student in bills:
        total_bill = float(student["total_bill"])
        total_paid = float(student["total_paid"])
        pending = max(total_bill - total_paid, 0)

        sheet.append([
            student["name"],
            student["roll"] or "-",
            student["enrollment_number"] or "-",
            student["mess_number"] or "-",
            student["breakfast_charge"],
            student["lunch_charge"],
            student["dinner_charge"],
            total_bill,
            total_paid,
            pending,
            student["status"]
        ])

    thin_border = Border(
        left=Side(style="thin", color="D9E2F3"),
        right=Side(style="thin", color="D9E2F3"),
        top=Side(style="thin", color="D9E2F3"),
        bottom=Side(style="thin", color="D9E2F3")
    )

    for row in sheet.iter_rows():
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

    for row in range(2, sheet.max_row + 1):
        for col in range(8, 11):
            sheet.cell(row=row, column=col).number_format = '₹#,##0.00'

    for column in sheet.columns:
        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        sheet.column_dimensions[
            column[0].column_letter
        ].width = max_length + 4

    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = "A2"

    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Student_Bill_Report_{selected_month}_{selected_year}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# --------------------------------------------------
# PAYMENT SUMMARY
# --------------------------------------------------

@app.route("/payment-summary")
def payment_summary():
    today = date.today()

    selected_month = request.args.get("month", today.month, type=int)
    selected_year = request.args.get("year", today.year, type=int)

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        cursor.execute("""
            SELECT
                COALESCE(SUM(breakfast), 0) AS breakfast_count,
                COALESCE(SUM(lunch), 0) AS lunch_count,
                COALESCE(SUM(dinner), 0) AS dinner_count
            FROM meals
            WHERE MONTH(meal_date) = %s
              AND YEAR(meal_date) = %s
        """, (selected_month, selected_year))

        meals_data = cursor.fetchone()

        total_bill = float(
            meals_data["breakfast_count"] * 30
            + meals_data["lunch_count"] * 40
            + meals_data["dinner_count"] * 50
        )

        cursor.execute("""
            SELECT COALESCE(SUM(amount), 0) AS total_paid
            FROM payments
            WHERE MONTH(bill_month) = %s
              AND YEAR(bill_month) = %s
        """, (selected_month, selected_year))

        payment_data = cursor.fetchone()

        total_collected = float(payment_data["total_paid"] or 0)
        pending_amount = max(0, total_bill - total_collected)

        collection_percentage = (
            round((total_collected / total_bill) * 100, 2)
            if total_bill > 0 else 0
        )

        progress_width = min(collection_percentage, 100)

    finally:
        db.close()

    return render_template(
        "payment_summary.html",
        total_bill=total_bill,
        total_collected=total_collected,
        pending_amount=pending_amount,
        collection_percentage=collection_percentage,
        progress_width=progress_width,
        selected_month=selected_month,
        selected_year=selected_year
    )


# --------------------------------------------------
# EXPENSES
# --------------------------------------------------

@app.route("/expenses", methods=["GET", "POST"])
def expenses():
    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        if request.method == "POST":
            expense_name = request.form["expense_name"]
            category = request.form["category"]
            amount = request.form["amount"]
            expense_date = request.form["expense_date"]
            note = request.form.get("note", "")

            cursor.execute("""
                INSERT INTO expenses
                (expense_name, category, amount, expense_date, note)
                VALUES (%s, %s, %s, %s, %s)
            """, (
                expense_name, category,
                amount, expense_date, note
            ))

            db.commit()
            return redirect(url_for("expenses"))

        cursor.execute("""
            SELECT * FROM expenses
            ORDER BY expense_date DESC
        """)

        all_expenses = cursor.fetchall()

        cursor.execute("""
            SELECT COALESCE(SUM(amount), 0) AS total
            FROM expenses
        """)

        total_expenses = cursor.fetchone()["total"] or 0

    finally:
        db.close()

    return render_template(
        "expenses.html",
        expenses=all_expenses,
        total_expenses=total_expenses
    )


# --------------------------------------------------
# DELETE EXPENSE
# --------------------------------------------------

@app.route("/delete-expense/<int:expense_id>")
def delete_expense(expense_id):
    db = get_db_connection()

    try:
        cursor = db.cursor()

        cursor.execute(
            "DELETE FROM expenses WHERE id = %s",
            (expense_id,)
        )

        db.commit()

    finally:
        db.close()

    return redirect(url_for("expenses"))


# --------------------------------------------------
# EDIT EXPENSE
# --------------------------------------------------

@app.route("/edit-expense/<int:expense_id>", methods=["GET", "POST"])
def edit_expense(expense_id):
    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        if request.method == "POST":
            expense_name = request.form["expense_name"]
            category = request.form["category"]
            amount = request.form["amount"]
            expense_date = request.form["expense_date"]
            note = request.form.get("note", "")

            cursor.execute("""
                UPDATE expenses
                SET
                    expense_name = %s,
                    category = %s,
                    amount = %s,
                    expense_date = %s,
                    note = %s
                WHERE id = %s
            """, (
                expense_name, category, amount,
                expense_date, note, expense_id
            ))

            db.commit()
            return redirect(url_for("expenses"))

        cursor.execute(
            "SELECT * FROM expenses WHERE id = %s",
            (expense_id,)
        )

        expense = cursor.fetchone()

    finally:
        db.close()

    if expense is None:
        return "Expense not found", 404

    return render_template(
        "edit_expense.html",
        expense=expense
    )


# --------------------------------------------------
# PROFIT AND LOSS REPORT
# --------------------------------------------------

@app.route("/profit-loss-report")
def profit_loss_report():
    today = date.today()

    selected_month = request.args.get("month", today.month, type=int)
    selected_year = request.args.get("year", today.year, type=int)

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        cursor.execute("""
            SELECT COALESCE(SUM(amount), 0) AS total_collection
            FROM payments
            WHERE MONTH(bill_month) = %s
              AND YEAR(bill_month) = %s
        """, (selected_month, selected_year))

        total_collection = float(
            cursor.fetchone()["total_collection"]
        )

        cursor.execute("""
            SELECT COALESCE(SUM(amount), 0) AS total_expenses
            FROM expenses
            WHERE MONTH(expense_date) = %s
              AND YEAR(expense_date) = %s
        """, (selected_month, selected_year))

        total_expenses = float(
            cursor.fetchone()["total_expenses"]
        )

        profit_loss = total_collection - total_expenses

    finally:
        db.close()

    return render_template(
        "profit_loss_report.html",
        selected_month=selected_month,
        selected_year=selected_year,
        total_collection=total_collection,
        total_expenses=total_expenses,
        profit_loss=profit_loss
    )


# --------------------------------------------------
# PROFIT AND LOSS PDF
# --------------------------------------------------

@app.route("/download-profit-loss-pdf")
def download_profit_loss_pdf():
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph,
        Spacer, Table, TableStyle
    )
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import inch

    today = date.today()

    selected_month = request.args.get("month", today.month, type=int)
    selected_year = request.args.get("year", today.year, type=int)

    db = get_db_connection()

    try:
        cursor = db.cursor(dictionary=True)

        cursor.execute("""
            SELECT COALESCE(SUM(amount), 0) AS total_collection
            FROM payments
            WHERE MONTH(bill_month) = %s
              AND YEAR(bill_month) = %s
        """, (selected_month, selected_year))

        total_collection = float(
            cursor.fetchone()["total_collection"]
        )

        cursor.execute("""
            SELECT COALESCE(SUM(amount), 0) AS total_expenses
            FROM expenses
            WHERE MONTH(expense_date) = %s
              AND YEAR(expense_date) = %s
        """, (selected_month, selected_year))

        total_expenses = float(
            cursor.fetchone()["total_expenses"]
        )

        profit_loss = total_collection - total_expenses

    finally:
        db.close()

    buffer = BytesIO()

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4
    )

    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph(
        "Monthly Profit &amp; Loss Report",
        styles["Title"]
    ))

    elements.append(Spacer(1, 0.3 * inch))

    data = [
        ["Description", "Amount (INR)"],
        ["Total Collection", f"Rs. {total_collection:.2f}"],
        ["Total Expenses", f"Rs. {total_expenses:.2f}"],
        ["Profit / Loss", f"Rs. {profit_loss:.2f}"]
    ]

    table = Table(
        data,
        colWidths=[3 * inch, 2 * inch]
    )

    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D3557")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 1, colors.grey),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("PADDING", (0, 0), (-1, -1), 10),
        ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#EAF0F8"))
    ]))

    elements.append(table)
    doc.build(elements)

    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Profit_Loss_Report_{selected_month}_{selected_year}.pdf",
        mimetype="application/pdf"
    )


# --------------------------------------------------
# RUN APPLICATION
# --------------------------------------------------

if __name__ == "__main__":
    app.run(debug=True)