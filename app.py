from flask import Flask, render_template, request, redirect, send_file
import pandas as pd
import plotly.express as px
from openpyxl import Workbook
import os
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Image,
    PageBreak
)

from reportlab.lib.styles import getSampleStyleSheet

from reportlab.lib import colors


app = Flask(__name__)

UPLOAD_FOLDER = "uploads"

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

os.makedirs("uploads", exist_ok=True)
os.makedirs("reports", exist_ok=True)
os.makedirs("data", exist_ok=True)


# ==========================
# LOAD DATA
# ==========================

def load_data():

    df = pd.read_csv("data/participants.csv")

    # Missing Value Handling

    df["Feedback_Score"] = pd.to_numeric(
        df["Feedback_Score"],
        errors="coerce"
    )

    df["Feedback_Score"] = df[
        "Feedback_Score"
    ].fillna(
        df["Feedback_Score"].mean()
    )

    df["Gender"] = df[
        "Gender"
    ].fillna(
        "Unknown"
    )

    df["Program_Name"] = df[
        "Program_Name"
    ].fillna(
        "Unknown"
    )

    df.drop_duplicates(
        inplace=True
    )

    # Feature Engineering

    df["Start_Date"] = pd.to_datetime(
        df["Start_Date"]
    )

    df["Month"] = df[
        "Start_Date"
    ].dt.strftime("%b")

    return df


# ==========================
# DASHBOARD
# ==========================

@app.route("/")
def dashboard():

    df = load_data()

    total_students = len(df)

    completed = len(
        df[df["Status"] == "Completed"]
    )

    ongoing = len(
        df[df["Status"] == "Ongoing"]
    )

    dropped = len(
        df[df["Status"] == "Dropped"]
    )

    avg_feedback = round(
        df["Feedback_Score"].mean(),
        2
    )

    completion_rate = round(
    (completed / total_students) * 100,2)if total_students > 0 else 0

    male = len(
        df[df["Gender"] == "Male"]
    )

    female = len(
        df[df["Gender"] == "Female"]
    )

    total_programs = df[
        "Program_Name"
    ].nunique()

    # ----------------------
    # Chart 1 Program Type
    # ----------------------

    fig1 = px.pie(
    df,
    names="Program_Type",
    hole=0.6,
    title="Participant Distribution by Program Type"
)

    fig1.update_traces(
        textinfo="percent+label"
)

    chart1 = fig1.to_html(
        full_html=False
    )

    # ----------------------
    # Chart 2 Status
    # ----------------------

    status = (
        df["Status"]
        .value_counts()
        .reset_index()
    )

    status.columns = [
        "Status",
        "Count"
    ]

    fig2 = px.bar(
        status,
        x="Status",
        y="Count",
        color="Status",
        text="Count",
        title="Completion Analysis"
    )

    fig2.update_traces(
        textposition="outside"
    )

    chart2 = fig2.to_html(
        full_html=False
    )

    # ----------------------
    # Chart 3 Popular Program
    # ----------------------

    popular = (
        df["Program_Name"]
        .value_counts()
        .reset_index()
    )

    popular.columns = [
        "Program Name",
        "Participants"
    ]

    fig3 = px.bar(
        popular,
        x="Program Name",
        y="Participants",
        text="Participants",
        color="Participants",
        title="Most Popular Programs"
    )

    fig3.update_traces(
        textposition="outside"
    )

    chart3 = fig3.to_html(
        full_html=False
    )

    # ----------------------
    # Chart 4 Monthly Trend
    # ----------------------

    monthly = (
        df.groupby("Month")
        .size()
        .reset_index(
            name="Participants"
        )
    )

    fig4 = px.line(
        monthly,
        x="Month",
        y="Participants",
        markers=True,
        title="Monthly Participation Trend"
    )

    chart4 = fig4.to_html(
        full_html=False
    )

    return render_template(
        "dashboard.html",
        total_students=total_students,
        completed=completed,
        ongoing=ongoing,
        dropped=dropped,
        avg_feedback=avg_feedback,
        completion_rate=completion_rate,
        male=male,
        female=female,
        total_programs=total_programs,
        chart1=chart1,
        chart2=chart2,
        chart3=chart3,
        chart4=chart4
    )


# ==========================
# TEMPLATE DOWNLOAD
# ==========================

@app.route("/download-template")
def download_template():

    template_path = (
        "data/participant_template.xlsx"
    )

    wb = Workbook()

    ws = wb.active

    headers = [
        "Student_ID",
        "Name",
        "Gender",
        "Program_Type",
        "Program_Name",
        "Start_Date",
        "End_Date",
        "Status",
        "Feedback_Score"
    ]

    for col, header in enumerate(
        headers,
        start=1
    ):
        ws.cell(
            row=1,
            column=col,
            value=header
        )

    wb.save(template_path)

    return send_file(
        template_path,
        as_attachment=True
    )


# ==========================
# CSV / EXCEL UPLOAD
# ==========================

@app.route(
    "/upload",
    methods=["POST"]
)
def upload():

    try:

        file = request.files["file"]

        if file.filename == "":
            return redirect("/")

        filepath = os.path.join(
            app.config["UPLOAD_FOLDER"],
            file.filename
        )

        file.save(filepath)

        extension = (
            file.filename
            .split(".")[-1]
            .lower()
        )

        if extension == "xlsx":

            df = pd.read_excel(
                filepath
            )

        elif extension == "csv":

            df = pd.read_csv(
                filepath
            )

        else:

            return "Only CSV or XLSX allowed"

        df.to_csv(
            "data/participants.csv",
            index=False
        )

        return redirect("/")

    except Exception as e:

        return str(e)

@app.route("/download-report")
def download_report():

    df = load_data()

    pdf_path = "reports/Student_Analytics_Report.pdf"

    # KPIs

    total_students = len(df)

    completed = len(
        df[df["Status"] == "Completed"]
    )

    ongoing = len(
        df[df["Status"] == "Ongoing"]
    )

    dropped = len(
        df[df["Status"] == "Dropped"]
    )

    avg_feedback = round(
        df["Feedback_Score"].mean(),
        2
    )

    completion_rate = round(
        (completed / total_students) * 100,
        2
    )

    # ==========================
    # Create Charts Images
    # ==========================

    fig1 = px.pie(
        df,
        names="Program_Type",
        hole=0.5,
        title="Program Distribution"
    )

    fig1.write_image(
        "reports/chart1.png"
    )

    status = (
        df["Status"]
        .value_counts()
        .reset_index()
    )

    status.columns = [
        "Status",
        "Count"
    ]

    fig2 = px.bar(
        status,
        x="Status",
        y="Count",
        color="Status",
        title="Completion Analysis"
    )

    fig2.write_image(
        "reports/chart2.png"
    )

    popular = (
        df["Program_Name"]
        .value_counts()
        .reset_index()
    )

    popular.columns = [
        "Program Name",
        "Participants"
    ]

    fig3 = px.bar(
        popular,
        x="Program Name",
        y="Participants",
        title="Most Popular Programs"
    )

    fig3.write_image(
        "reports/chart3.png"
    )

    monthly = (
        df.groupby("Month")
        .size()
        .reset_index(
            name="Participants"
        )
    )

    fig4 = px.line(
        monthly,
        x="Month",
        y="Participants",
        markers=True,
        title="Monthly Participation Trend"
    )

    fig4.write_image(
        "reports/chart4.png"
    )

    # ==========================
    # PDF Creation
    # ==========================

    doc = SimpleDocTemplate(
        pdf_path
    )

    styles = getSampleStyleSheet()

    content = []

    title = Paragraph(
        "Student Analytics Report",
        styles["Title"]
    )

    content.append(title)

    content.append(
        Spacer(1,20)
    )

    # KPI Section

    content.append(
        Paragraph(
            f"Total Participants : {total_students}",
            styles["Heading3"]
        )
    )

    content.append(
        Paragraph(
            f"Completed : {completed}",
            styles["Heading3"]
        )
    )

    content.append(
        Paragraph(
            f"Ongoing : {ongoing}",
            styles["Heading3"]
        )
    )

    content.append(
        Paragraph(
            f"Dropped : {dropped}",
            styles["Heading3"]
        )
    )

    content.append(
        Paragraph(
            f"Average Feedback : {avg_feedback}",
            styles["Heading3"]
        )
    )

    content.append(
        Paragraph(
            f"Completion Rate : {completion_rate} %",
            styles["Heading3"]
        )
    )

    content.append(
        Spacer(1,20)
    )

    # Chart 1

    content.append(
        Paragraph(
            "Program Distribution",
            styles["Heading2"]
        )
    )

    content.append(
        Image(
            "reports/chart1.png",
            width=400,
            height=300
        )
    )

    content.append(
        PageBreak()
    )

    # Chart 2

    content.append(
        Paragraph(
            "Completion Analysis",
            styles["Heading2"]
        )
    )

    content.append(
        Image(
            "reports/chart2.png",
            width=400,
            height=300
        )
    )

    content.append(
        PageBreak()
    )

    # Chart 3

    content.append(
        Paragraph(
            "Most Popular Programs",
            styles["Heading2"]
        )
    )

    content.append(
        Image(
            "reports/chart3.png",
            width=400,
            height=300
        )
    )

    content.append(
        PageBreak()
    )

    # Chart 4

    content.append(
        Paragraph(
            "Monthly Participation Trend",
            styles["Heading2"]
        )
    )

    content.append(
        Image(
            "reports/chart4.png",
            width=400,
            height=300
        )
    )

    doc.build(content)
    for file in [
    "reports/chart1.png",
    "reports/chart2.png",
    "reports/chart3.png",
    "reports/chart4.png"]:
        if os.path.exists(file):
            os.remove(file)

    return send_file(
        pdf_path,
        as_attachment=True
    )

if __name__ == "__main__":
    app.run(
        debug=True
    )