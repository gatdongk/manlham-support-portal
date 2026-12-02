from flask import (
    Flask, jsonify, render_template, request,
    session, redirect, url_for, send_file, abort
)

from io import BytesIO
import sqlite3
import json
import os
from flask_wtf.csrf import CSRFProtect
from datetime import datetime
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# PDF REPORT IMPORTS

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle
)

from database import (
    create_table,
    DATABASE,
    USE_POSTGRES,
    get_connection,
    create_admin_table,
    save_request,
    get_all_requests,
    update_request_status,
    delete_request,
    verify_admin,
    edit_request
)

from config import SECRET_KEY

app = Flask(__name__)
app.secret_key = SECRET_KEY

app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax", SESSION_COOKIE_SECURE=os.environ.get("RENDER") == "true", WTF_CSRF_TIME_LIMIT=3600)
csrf = CSRFProtect(app)


create_table()
create_admin_table()


# 1. HOME PAGE
@app.route("/")
def home():
    return render_template("index.html")


# 2. API
@app.route("/api")
def api():
    return jsonify({
        "status": "success",
        "application": "Manlham Tech Support Service Portal",
        "platform": "Kali Linux ARM64"
    })

# 3. ABOUT PAGE
@app.route("/about")
def about():
    return render_template("about.html")

# 4. CUSTOMER SERVICE REQUEST
@app.route("/request", methods=["GET", "POST"])
def service_request():

    if request.method == "POST":

        full_name = request.form.get("full_name", "").strip()
        phone = request.form.get("phone", "").strip()
        email = request.form.get("email", "").strip()
        location = request.form.get("location", "").strip()
        service = request.form.get("service", "").strip()
        description = request.form.get("description", "").strip()

        if not all([
            full_name,
            phone,
            location,
            service,
            description
        ]):
            return "Please complete all required fields.", 400

        save_request(
            full_name,
            phone,
            email,
            location,
            service,
            description
        )

        print("\nNEW CUSTOMER REQUEST SAVED")
        print("Customer:", full_name)
        print("Service:", service)
        print("Status: Pending")

        return """
        <h1>Request Received Successfully!</h1>
        <p>Thank you for contacting Manlham Tech Support.</p>
        <p>Your request has been saved successfully.</p>
        <a href="/">Return to Homepage</a>
        """

    return render_template("request.html")


# 5. ADMIN LOGIN
@app.route("/login", methods=["GET", "POST"])
def login():

    if session.get("admin_logged_in"):
        return redirect(url_for("admin_dashboard"))

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        if verify_admin(username, password):

            session.clear()
            session["admin_logged_in"] = True
            session["admin_username"] = username

            return redirect(url_for("admin_dashboard"))

        return render_template(
            "login.html",
            error="Invalid username or password."
        ), 401

    return render_template("login.html")


# 6. ADMIN DASHBOARD
@app.route("/admin")
def admin_dashboard():

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))

    requests_list = get_all_requests()

    # DASHBOARD STATISTICS
    total_requests = len(requests_list)

    pending_requests = sum(
        1 for item in requests_list
        if item["status"] == "Pending"
    )

    in_progress_requests = sum(
        1 for item in requests_list
        if item["status"] == "In Progress"
    )

    completed_requests = sum(
        1 for item in requests_list
        if item["status"] == "Completed"
    )
    # ANALYTICS CHART DATA

    status_chart_data = [
        pending_requests,
        in_progress_requests,
        completed_requests
    ]

    service_counts = {}

    for item in get_all_requests():
        service_name = item["service"]

        service_counts[service_name] = (
            service_counts.get(service_name, 0) + 1
        )

    service_chart_labels = list(service_counts.keys())
    service_chart_data = list(service_counts.values())

    # DAILY ACTIVITY DATA

    activity_counts = {}

    for item in get_all_requests():
        request_date = item["created_at"][:10]

        activity_counts[request_date] = (
            activity_counts.get(request_date, 0) + 1
        )

    activity_dates = sorted(activity_counts.keys())

    activity_data = [
        activity_counts[date]
        for date in activity_dates
    ]
    # MONTHLY REQUEST TRENDS

    monthly_counts = {}

    for item in requests_list:

        month = item["created_at"][:7]

        monthly_counts[month] = (
            monthly_counts.get(month, 0) + 1
        )

    monthly_labels = sorted(monthly_counts.keys())

    monthly_data = [
        monthly_counts[month]
        for month in monthly_labels
    ]

    # SERVICE PERFORMANCE ANALYTICS

    service_performance = {}

    for item in requests_list:

        service_name = item["service"]
        status = item["status"]

        if service_name not in service_performance:
            service_performance[service_name] = {
                "total": 0,
                "pending": 0,
                "in_progress": 0,
                "completed": 0
            }

        service_performance[service_name]["total"] += 1

        if status == "Pending":
            service_performance[service_name]["pending"] += 1

        elif status == "In Progress":
            service_performance[service_name]["in_progress"] += 1

        elif status == "Completed":
            service_performance[service_name]["completed"] += 1

    # SERVICE PERFORMANCE CHART DATA

    performance_labels = list(service_performance.keys())

    performance_pending = [
        service_performance[name]["pending"]
        for name in performance_labels
    ]

    performance_in_progress = [
        service_performance[name]["in_progress"]
        for name in performance_labels
    ]

    performance_completed = [
        service_performance[name]["completed"]
        for name in performance_labels
    ]

    # OVERALL PERFORMANCE INDICATORS

    completion_rate = (
        round((completed_requests / total_requests) * 100, 1)
        if total_requests > 0 else 0
    )

    active_months = len(monthly_counts)

    average_monthly_requests = (
        round(total_requests / active_months, 1)
        if active_months > 0 else 0
    )

    most_requested_service = (
        max(
            service_performance,
            key=lambda name: service_performance[name]["total"]
        )
        if service_performance else "N/A"
    )

    best_performing_service = (
        max(
            service_performance,
            key=lambda name: (
                service_performance[name]["completed"]
                / service_performance[name]["total"]
            )
        )
        if service_performance else "N/A"
    )

    best_service_completion_rate = (
        round(
            service_performance[best_performing_service]["completed"]
            / service_performance[best_performing_service]["total"] * 100,
            1
        )
        if best_performing_service != "N/A" else 0
    )
    search_query = request.args.get("search", "").strip()
    status_filter = request.args.get("status", "").strip()
    # SEARCH REQUESTS
    if search_query:
        requests_list = [
            item for item in requests_list
            if search_query.lower() in item["full_name"].lower()
            or search_query.lower() in item["phone"].lower()
            or search_query.lower() in item["service"].lower()
            or search_query.lower() in item["location"].lower()
        ]

    # FILTER BY STATUS
    if status_filter in ["Pending", "In Progress", "Completed"]:
        requests_list = [
            item for item in requests_list
            if item["status"] == status_filter
        ]


    return render_template(
        "admin.html",
        requests=requests_list,
        search_query=search_query,
        status_filter=status_filter,
        total_requests=total_requests,
        pending_requests=pending_requests,
        in_progress_requests=in_progress_requests,
        completed_requests=completed_requests,
        status_chart_data=status_chart_data,
        service_chart_labels=service_chart_labels,
        service_chart_data=service_chart_data,
        activity_dates=activity_dates,
        activity_data=activity_data,
        monthly_labels=monthly_labels,
        monthly_data=monthly_data,
        performance_labels=performance_labels,
        performance_pending=performance_pending,
        performance_in_progress=performance_in_progress,
        performance_completed=performance_completed,
        completion_rate=completion_rate,
        average_monthly_requests=average_monthly_requests,
        most_requested_service=most_requested_service,
        best_performing_service=best_performing_service,
        best_service_completion_rate=best_service_completion_rate
)

# SHARED DATE RANGE FILTER

def get_report_requests():

    start_date = request.args.get("start_date", "").strip()
    end_date = request.args.get("end_date", "").strip()

    try:
        if start_date:
            datetime.strptime(start_date, "%Y-%m-%d")

        if end_date:
            datetime.strptime(end_date, "%Y-%m-%d")

    except ValueError:
        abort(400, description="Invalid date format.")

    if start_date and end_date and start_date > end_date:
        abort(400, description="Start date cannot be later than end date.")

    requests_list = get_all_requests()

    return [
        item for item in requests_list
        if (not start_date or item["created_at"][:10] >= start_date)
        and (not end_date or item["created_at"][:10] <= end_date)
    ]

# REPORTING PERIOD LABEL

def get_report_period_label():

    start_date = request.args.get("start_date", "").strip()
    end_date = request.args.get("end_date", "").strip()

    if start_date and end_date:

        start = datetime.strptime(
            start_date, "%Y-%m-%d"
        ).strftime("%d %B %Y")

        end = datetime.strptime(
            end_date, "%Y-%m-%d"
        ).strftime("%d %B %Y")

        return f"{start} to {end}"

    elif start_date:

        start = datetime.strptime(
            start_date, "%Y-%m-%d"
        ).strftime("%d %B %Y")

        return f"From {start} onward"

    elif end_date:

        end = datetime.strptime(
            end_date, "%Y-%m-%d"
        ).strftime("%d %B %Y")

        return f"Up to {end}"

    return "All dates"

# EXPORT SERVICE REQUESTS TO EXCEL

@app.route("/admin/export-excel")
def export_excel():

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))

    requests_list = get_report_requests()
    report_period = get_report_period_label()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Service Requests"

    # EXCEL HEADERS
    headers = [
        "ID",
        "Customer Name",
        "Phone",
        "Email",
        "Location",
        "Service",
        "Description",
        "Status",
        "Date Submitted"
    ]

    sheet.append(headers)

    # STYLE HEADER
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="800020",
            end_color="800020",
            fill_type="solid"
        )
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # ADD REQUEST DATA
    for item in requests_list:
        sheet.append([
            item["id"],
            item["full_name"],
            item["phone"],
            item["email"],
            item["location"],
            item["service"],
            item["description"],
            item["status"],
            item["created_at"]
        ])

    # COLUMN WIDTHS
    column_widths = {
        "A": 10,
        "B": 25,
        "C": 18,
        "D": 28,
        "E": 20,
        "F": 22,
        "G": 45,
        "H": 18,
        "I": 22
    }

    for column, width in column_widths.items():
        sheet.column_dimensions[column].width = width

    # FORMAT DATA ROWS
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

    # EXCEL USABILITY
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    # CREATE REPORT SUMMARY WORKSHEET

    summary_sheet = workbook.create_sheet(
        "Report Summary", 0
    )

    summary_sheet.merge_cells("A1:B1")

    summary_sheet["A1"] = "MANLHAM TECH SUPPORT"
    summary_sheet["A1"].font = Font(
        bold=True,
        size=18,
        color="FFFFFF"
    )

    summary_sheet["A1"].fill = PatternFill(
        start_color="800020",
        end_color="800020",
        fill_type="solid"
    )

    summary_sheet["A1"].alignment = Alignment(
        horizontal="center"
    )

    summary_sheet["A3"] = "Reporting Period"
    summary_sheet["B3"] = report_period

    summary_sheet["A4"] = "Generated"
    summary_sheet["B4"] = datetime.now().strftime(
        "%d %B %Y, %H:%M"
    )

    summary_sheet["A6"] = "Total Requests"
    summary_sheet["B6"] = len(requests_list)

    summary_sheet["A7"] = "Pending"
    summary_sheet["B7"] = sum(
        1 for item in requests_list
        if item["status"] == "Pending"
    )

    summary_sheet["A8"] = "In Progress"
    summary_sheet["B8"] = sum(
        1 for item in requests_list
        if item["status"] == "In Progress"
    )

    summary_sheet["A9"] = "Completed"
    summary_sheet["B9"] = sum(
        1 for item in requests_list
        if item["status"] == "Completed"
    )

    # STYLE SUMMARY WORKSHEET

    for row in [3, 4, 6, 7, 8, 9]:

        summary_sheet[f"A{row}"].font = Font(
            bold=True,
            color="800020"
        )

        summary_sheet[f"B{row}"].alignment = Alignment(
            horizontal="left"
        )

    summary_sheet.column_dimensions["A"].width = 25
    summary_sheet.column_dimensions["B"].width = 35

    summary_sheet.freeze_panes = "A3"

    workbook.active = 0

    # GENERATE EXCEL FILE
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="manlham_service_requests.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# EXPORT SERVICE REQUESTS TO PDF

@app.route("/admin/export-pdf")
def export_pdf():

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))

    requests_list = get_report_requests()
    report_period = get_report_period_label()

    # CALCULATE REPORT STATISTICS
    total_requests = len(requests_list)

    pending_requests = sum(
        1 for item in requests_list
        if item["status"] == "Pending"
    )

    in_progress_requests = sum(
        1 for item in requests_list
        if item["status"] == "In Progress"
    )

    completed_requests = sum(
        1 for item in requests_list
        if item["status"] == "Completed"
    )

    # CREATE PDF DOCUMENT
    output = BytesIO()

    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=25,
        leftMargin=25,
        topMargin=30,
        bottomMargin=30
    )

    styles = getSampleStyleSheet()
    elements = []

    # REPORT TITLE
    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Title"],
        textColor=colors.HexColor("#800020"),
        alignment=TA_CENTER,
        fontSize=20,
        spaceAfter=5
    )

    subtitle_style = ParagraphStyle(
        "ReportSubtitle",
        parent=styles["Normal"],
        alignment=TA_CENTER,
        fontSize=10,
        spaceAfter=8
    )

    elements.append(
        Paragraph("MANLHAM TECH SUPPORT", title_style)
    )

    elements.append(
        Paragraph(
            "Your Problem Is Our Problem",
            subtitle_style
        )
    )

    elements.append(
        Paragraph(
            "<b>SERVICE REQUESTS REPORT</b>",
            subtitle_style
        )
    )

    # REPORT GENERATION DATE

    elements.append(
        Paragraph(
            "Generated: " + datetime.now().strftime(
                "%d %B %Y, %H:%M"
            ),
            subtitle_style
        )
    )

    # REPORTING PERIOD

    elements.append(
        Paragraph(
            "<b>Reporting Period:</b> "
            + escape(report_period),
            subtitle_style
        )
    )

    elements.append(Spacer(1, 15))

    # SUMMARY STATISTICS
    summary_data = [
        ["Total Requests", "Pending", "In Progress", "Completed"],
        [
            str(total_requests),
            str(pending_requests),
            str(in_progress_requests),
            str(completed_requests)
        ]
    ]

    summary_table = Table(
        summary_data,
        colWidths=[185, 185, 185, 185]
    )

    summary_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#800020")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey)
    ]))

    elements.append(summary_table)
    elements.append(Spacer(1, 20))

    # TABLE TEXT STYLE
    cell_style = ParagraphStyle(
        "TableCell",
        parent=styles["Normal"],
        fontSize=6.5,
        leading=8,
        wordWrap="CJK"
    )

    header_style = ParagraphStyle(
        "TableHeader",
        parent=cell_style,
        textColor=colors.white,
        fontName="Helvetica-Bold"
    )

    # TABLE HEADERS
    headers = [
        "ID",
        "Customer",
        "Phone",
        "Email",
        "Service",
        "Location",
        "Description",
        "Status",
        "Date Submitted"
    ]

    table_data = [
        [Paragraph(header, header_style) for header in headers]
    ]

    # ADD CUSTOMER REQUESTS
    for item in requests_list:

        row = [
            item["id"],
            item["full_name"],
            item["phone"],
            item["email"],
            item["service"],
            item["location"],
            item["description"],
            item["status"],
            item["created_at"]
        ]

        formatted_row = [
            Paragraph(
                escape(str(value or "")),
                cell_style
            )
            for value in row
        ]

        table_data.append(formatted_row)

    # CREATE REQUEST TABLE
    requests_table = Table(
        table_data,
        colWidths=[
            25, 85, 65, 90, 75,
            70, 205, 65, 90
        ],
        repeatRows=1
    )

    requests_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#800020")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
            colors.white,
            colors.HexColor("#F5F5F5")
        ]),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5)
    ]))

    elements.append(requests_table)

    # GENERATE PDF
    document.build(elements)

    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="manlham_service_requests.pdf",
        mimetype="application/pdf"
    )


# VIEW INDIVIDUAL SERVICE REQUEST

@app.route("/admin/request/<int:request_id>")
def view_request(request_id):

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))

    requests_list = get_all_requests()

    request_item = next(
        (item for item in requests_list if item["id"] == request_id),
        None
    )

    if request_item is None:
        return "Service request not found", 404

    return render_template(
        "request_details.html",
        request_item=request_item
    )

# EDIT SERVICE REQUEST ROUTE

@app.route("/admin/edit-request/<int:request_id>", methods=["GET", "POST"])
def edit_service_request(request_id):

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))

    requests_list = get_all_requests()

    request_item = next(
        (item for item in requests_list if item["id"] == request_id),
        None
    )

    if request_item is None:
        return "Service request not found", 404

    if request.method == "POST":

        full_name = request.form.get("full_name", "").strip()
        phone = request.form.get("phone", "").strip()
        email = request.form.get("email", "").strip()
        location = request.form.get("location", "").strip()
        service = request.form.get("service", "").strip()
        description = request.form.get("description", "").strip()

        if not all([
            full_name,
            phone,
            location,
            service,
            description
        ]):
            return "Please complete all required fields.", 400

        edit_request(
            request_id,
            full_name,
            phone,
            email,
            location,
            service,
            description
        )

        return redirect(url_for("view_request", request_id=request_id))

    return render_template(
        "edit_request.html",
        request_item=request_item
    )

# DELETE SERVICE REQUEST ROUTE

@app.route("/admin/delete-request/<int:request_id>", methods=["POST"])
def delete_service_request(request_id):

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))

    delete_request(request_id)

    return redirect(url_for("admin_dashboard"))

# 7. UPDATE REQUEST STATUS
@app.route("/admin/update-status/<int:request_id>", methods=["POST"])
def admin_update_status(request_id):

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))

    new_status = request.form.get("status", "").strip()

    allowed_statuses = [
        "Pending",
        "In Progress",
        "Completed"
    ]

    if new_status not in allowed_statuses:
        return "Invalid status.", 400

    update_request_status(request_id, new_status)

    return redirect(url_for("admin_dashboard"))


# 8. ADMIN LOGOUT
@app.route("/logout", methods=["POST"])
def logout():

    session.clear()

    return redirect(url_for("login"))



# ADMIN DATABASE BACKUP

@app.route("/admin/backup-database")
def backup_database():

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    try:

        if USE_POSTGRES:

            connection = get_connection()

            try:
                requests = connection.execute("""
                    SELECT * FROM service_requests
                    ORDER BY id
                """).fetchall()

                admins = connection.execute("""
                    SELECT id, username FROM admins
                    ORDER BY id
                """).fetchall()

                backup_data = {
                    "format": "manlham-support-portal-json-v1",
                    "exported_at": datetime.now().isoformat(),
                    "service_requests": [
                        dict(item) for item in requests
                    ],
                    "admins": [
                        dict(item) for item in admins
                    ],
                    "note": (
                        "Administrator password hashes are excluded. "
                        "Recreate administrator accounts when restoring."
                    )
                }

                backup_memory = BytesIO(
                    json.dumps(
                        backup_data,
                        default=str,
                        indent=2
                    ).encode("utf-8")
                )

            finally:
                connection.close()

            filename = f"manlham_support_backup_{timestamp}.json"

            return send_file(
                backup_memory,
                mimetype="application/json",
                as_attachment=True,
                download_name=filename
            )

        else:

            source_connection = sqlite3.connect(DATABASE)

            backup_connection = sqlite3.connect(":memory:")

            try:
                source_connection.backup(backup_connection)

                backup_data = backup_connection.serialize()

                backup_memory = BytesIO(backup_data)

            finally:
                source_connection.close()
                backup_connection.close()

            filename = f"manlham_support_backup_{timestamp}.db"

            return send_file(
                backup_memory,
                mimetype="application/x-sqlite3",
                as_attachment=True,
                download_name=filename
            )

    except Exception:
        app.logger.exception("Database backup failed")
        return "Database backup failed. Please check the application logs.", 500

# ADMIN NEW REQUEST NOTIFICATIONS API

@app.route("/admin/api/new-requests")
def admin_new_requests():

    if not session.get("admin_logged_in"):
        return jsonify({"error": "Unauthorized"}), 401

    try:
        since_id = int(request.args.get("since_id", 0))
    except ValueError:
        return jsonify({"error": "Invalid request ID"}), 400

    requests_list = get_all_requests()

    latest_id = max(
        (item["id"] for item in requests_list),
        default=0
    )

    new_requests = sorted(
        [
            item for item in requests_list
            if item["id"] > since_id
        ],
        key=lambda item: item["id"]
    )

    notifications = [
        {
            "id": item["id"],
            "full_name": item["full_name"],
            "service": item["service"],
            "created_at": item["created_at"],
            "status": item["status"]
        }
        for item in new_requests
    ]

    pending_count = sum(
        1 for item in requests_list
        if item["status"] == "Pending"
    )

    return jsonify({
        "latest_id": latest_id,
        "pending_count": pending_count,
        "new_requests": notifications
    })


# START FLASK APPLICATION

if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=5001,
        debug=True
    )
