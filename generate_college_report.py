"""
pip install pandas xlsxwriter faker
"""

from __future__ import annotations

import random
from typing import List, Dict

import pandas as pd
from faker import Faker


OUTPUT_FILE = "college_report.xlsx"
SHEET_NAME = "College Report"
TOTAL_STUDENTS = 100


def generate_student_data(total_students: int = TOTAL_STUDENTS) -> List[Dict[str, object]]:
    """Generate base student data without calculated columns."""
    fake = Faker("en_IN")
    Faker.seed(42)
    random.seed(42)

    students: List[Dict[str, object]] = []

    for index in range(1, total_students + 1):
        students.append(
            {
                "Student_ID": f"S{index:03d}",
                "Student_Name": fake.name(),
                "Subject1_Marks": random.randint(35, 100),
                "Subject2_Marks": random.randint(35, 100),
                "Subject3_Marks": random.randint(35, 100),
                "Subject4_Marks": random.randint(35, 100),
                "Total_Marks": "",
                "Percentage (%)": "",
                "Grade": "",
            }
        )

    return students


def create_excel_report(output_file: str = OUTPUT_FILE) -> None:
    """Create a formatted Excel report with formulas and a chart."""
    total_students = TOTAL_STUDENTS
    df = pd.DataFrame(generate_student_data())

    # Sort by raw subject total so the top students chart reflects the strongest performers.
    chart_df = df.copy()
    chart_df["Sort_Total"] = (
        chart_df["Subject1_Marks"]
        + chart_df["Subject2_Marks"]
        + chart_df["Subject3_Marks"]
        + chart_df["Subject4_Marks"]
    )
    top_10 = (
        chart_df.nlargest(10, "Sort_Total")[["Student_Name", "Sort_Total"]]
        .sort_values("Sort_Total", ascending=False)
        .reset_index(drop=True)
    )

    with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name=SHEET_NAME, index=False, startrow=0)
        top_10.to_excel(writer, sheet_name="ChartData", index=False)

        workbook = writer.book
        worksheet = writer.sheets[SHEET_NAME]
        chart_sheet = writer.sheets["ChartData"]

        # Define reusable cell formats for a polished report layout.
        header_format = workbook.add_format(
            {
                "bold": True,
                "align": "center",
                "valign": "vcenter",
                "bg_color": "#D9EAF7",
                "border": 1,
            }
        )
        text_format = workbook.add_format({"align": "center", "valign": "vcenter", "border": 1})
        number_format = workbook.add_format(
            {"align": "center", "valign": "vcenter", "border": 1, "num_format": "0"}
        )
        percentage_format = workbook.add_format(
            {"align": "center", "valign": "vcenter", "border": 1, "num_format": "0.00"}
        )
        grade_format = workbook.add_format({"align": "center", "valign": "vcenter", "border": 1})

        # Apply header styling.
        for col_num, column_name in enumerate(df.columns):
            worksheet.write(0, col_num, column_name, header_format)

        # Set row height for readability.
        worksheet.set_row(0, 24)

        # Adjust column widths and apply alignment/borders.
        worksheet.set_column("A:A", 12, text_format)
        worksheet.set_column("B:B", 24, text_format)
        worksheet.set_column("C:F", 16, number_format)
        worksheet.set_column("G:G", 14, number_format)
        worksheet.set_column("H:H", 14, percentage_format)
        worksheet.set_column("I:I", 12, grade_format)

        # Add formulas for totals, percentages, and grades for all 100 students.
        for row_num in range(2, total_students + 2):
            worksheet.write_formula(row_num - 1, 6, f"=SUM(C{row_num}:F{row_num})", number_format)
            worksheet.write_formula(row_num - 1, 7, f"=(G{row_num}/400)*100", percentage_format)
            worksheet.write_formula(
                row_num - 1,
                8,
                f'=IF(H{row_num}>=90,"A+",IF(H{row_num}>=75,"A",IF(H{row_num}>=60,"B",IF(H{row_num}>=50,"C","Fail"))))',
                grade_format,
            )

        # Freeze the header row and enable autofilter for a professional sheet experience.
        worksheet.freeze_panes(1, 0)
        worksheet.autofilter(0, 0, total_students, len(df.columns) - 1)

        # Hide raw chart data sheet to keep the workbook presentation clean.
        chart_sheet.hide()

        # Create a bar chart for top 10 students by total marks.
        chart = workbook.add_chart({"type": "bar"})
        chart.add_series(
            {
                "name": "Top 10 Total Marks",
                "categories": f"=ChartData!$A$2:$A$11",
                "values": f"=ChartData!$B$2:$B$11",
                "fill": {"color": "#5B9BD5"},
                "border": {"color": "#2F5597"},
                "data_labels": {"value": True},
            }
        )
        chart.set_title({"name": "Top 10 Students by Total Marks"})
        chart.set_x_axis({"name": "Total Marks", "major_gridlines": {"visible": False}})
        chart.set_y_axis({"name": "Student Names", "reverse": True})
        chart.set_legend({"none": True})
        chart.set_size({"width": 820, "height": 420})

        # Insert the chart to the right of the dataset.
        worksheet.insert_chart("K2", chart)


if __name__ == "__main__":
    create_excel_report()
    print(f"Excel report created successfully: {OUTPUT_FILE}")
