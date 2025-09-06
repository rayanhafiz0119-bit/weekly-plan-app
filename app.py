import streamlit as st
import openpyxl
from openpyxl.styles import Alignment, Font
from datetime import datetime, timedelta
from io import BytesIO

# Default schedules for each Year
GRADE_SCHEDULES = {
    "Year 1": ["Sunday", "Tuesday", "Wednesday"],
    "Year 2": ["Monday", "Wednesday"],
    "Year 3": ["Sunday", "Tuesday", "Thursday"],
}

def create_weekly_plan(start_date, subject, teacher, textbook, year, semester, quarter,
                       lesson_name, duration_weeks, weekdays=None):
    if weekdays is None and year in GRADE_SCHEDULES:
        weekdays = GRADE_SCHEDULES[year]
    if weekdays is None:
        raise ValueError("Provide weekdays or a valid year")

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Weekly Plan"

    start_date = datetime.strptime(start_date, "%Y-%m-%d")
    row = 1

    for week in range(1, duration_weeks + 1):
        week_start = start_date + timedelta(weeks=(week-1))
        week_end = week_start + timedelta(days=4)

        # Header
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        sheet.cell(row=row, column=1).value = "Virginia International School"
        sheet.cell(row=row, column=1).alignment = Alignment(horizontal="center")
        sheet.cell(row=row, column=1).font = Font(bold=True, size=14)
        row += 1

        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        sheet.cell(row=row, column=1).value = "Weekly Breakdown"
        sheet.cell(row=row, column=1).alignment = Alignment(horizontal="center")
        sheet.cell(row=row, column=1).font = Font(bold=True)
        row += 1

        sheet.cell(row=row, column=1).value = f"Week No. ({week}) From {week_start.strftime('%d %b %Y')} to {week_end.strftime('%d %b %Y')}"
        row += 1
        sheet.cell(row=row, column=1).value = f"School Year 2024/2025"
        row += 1
        sheet.cell(row=row, column=1).value = f"Subject: {subject}"
        sheet.cell(row=row, column=4).value = f"Teacher: {teacher}"
        sheet.cell(row=row, column=5).value = f"Textbook: {textbook}"
        row += 2

        sheet.cell(row=row, column=1).value = f"Semester {semester}"
        row += 1
        sheet.cell(row=row, column=1).value = f"Quarter {quarter}"
        row += 1
        sheet.cell(row=row, column=1).value = f"Date From {week_start.strftime('%d %b')} to {week_end.strftime('%d %b')}"
        row += 1
        sheet.cell(row=row, column=1).value = f"Year: {year}"
        row += 1

        # Lessons
        for day in ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday"]:
            sheet.cell(row=row, column=1).value = day
            if day in weekdays:
                sheet.cell(row=row, column=2).value = lesson_name
            row += 1

        # Extra rows
        sheet.cell(row=row, column=1).value = "Projects"
        row += 1
        sheet.cell(row=row, column=1).value = "Comments"
        row += 2

    # Save to memory
    file = BytesIO()
    workbook.save(file)
    file.seek(0)
    return file


# ---------------- Streamlit App ----------------
st.title("📘 Weekly Plan Generator")

# Inputs
year = st.selectbox("Choose Year/Grade", ["Year 1", "Year 2", "Year 3"])
lesson_name = st.text_input("Lesson Name", "Lesson 1: My Family")
duration_weeks = st.number_input("Duration (weeks)", min_value=1, max_value=20, value=2)
subject = st.text_input("Subject", "Social Studies")
teacher = st.text_input("Teacher Name", "Rayan Hafiz")
textbook = st.text_input("Textbook", "Oxford")
semester = st.number_input("Semester", min_value=1, max_value=2, value=1)
quarter = st.number_input("Quarter", min_value=1, max_value=4, value=1)
start_date = st.date_input("Start Date", datetime(2024, 9, 1))

if st.button("Generate Plan"):
    file = create_weekly_plan(
        start_date=start_date.strftime("%Y-%m-%d"),
        subject=subject,
        teacher=teacher,
        textbook=textbook,
        year=year,
        semester=semester,
        quarter=quarter,
        lesson_name=lesson_name,
        duration_weeks=duration_weeks
    )
  st.success("✅ Plan created successfully!")
    st.download_button(
        label="📥 Download Excel File",
        data=file,
        file_name="weekly_plan.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
