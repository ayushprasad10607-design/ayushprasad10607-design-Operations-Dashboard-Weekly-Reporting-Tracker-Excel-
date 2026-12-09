"""Build an Excel Operations Dashboard from a task-tracking CSV file.

Usage:
    python operations_dashboard.py
    python operations_dashboard.py --input tasks.csv --output operations_dashboard.xlsx

Dependencies:
    pip install XlsxWriter
"""

from __future__ import annotations

import argparse
import csv
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import xlsxwriter


REQUIRED_COLUMNS = {
    "Task_ID",
    "Task_Name",
    "Owner",
    "Department",
    "Priority",
    "Status",
    "Start_Date",
    "Due_Date",
    "Completion_Date",
    "Progress_Percent",
    "Notes",
}

VALID_STATUSES = ["Not Started", "In Progress", "Blocked", "Completed"]
VALID_PRIORITIES = ["Low", "Medium", "High", "Critical"]
STATUS_ALIASES = {
    "not started": "Not Started",
    "in progress": "In Progress",
    "blocked": "Blocked",
    "completed": "Completed",
    "complete": "Completed",
    "done": "Completed",
}


def parse_date(value: str) -> date | None:
    """Parse YYYY-MM-DD dates; return None for blank values."""
    value = (value or "").strip()
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(f"Invalid date '{value}'. Use YYYY-MM-DD.") from exc


def clean_task(raw: dict[str, str], row_number: int) -> dict[str, Any]:
    """Validate and normalize one task record from the CSV file."""
    task = {key: (raw.get(key) or "").strip() for key in REQUIRED_COLUMNS}

    if not task["Task_ID"]:
        raise ValueError(f"Row {row_number}: Task_ID cannot be blank.")
    if not task["Task_Name"]:
        raise ValueError(f"Row {row_number}: Task_Name cannot be blank.")

    status_key = task["Status"].lower()
    task["Status"] = STATUS_ALIASES.get(status_key, task["Status"])
    if task["Status"] not in VALID_STATUSES:
        raise ValueError(
            f"Row {row_number}: invalid Status '{task['Status']}'. "
            f"Choose one of: {', '.join(VALID_STATUSES)}."
        )

    if task["Priority"] not in VALID_PRIORITIES:
        raise ValueError(
            f"Row {row_number}: invalid Priority '{task['Priority']}'. "
            f"Choose one of: {', '.join(VALID_PRIORITIES)}."
        )

    task["Start_Date"] = parse_date(task["Start_Date"])
    task["Due_Date"] = parse_date(task["Due_Date"])
    task["Completion_Date"] = parse_date(task["Completion_Date"])

    try:
        progress = int(float(task["Progress_Percent"] or 0))
    except ValueError as exc:
        raise ValueError(
            f"Row {row_number}: Progress_Percent must be a number from 0 to 100."
        ) from exc
    if not 0 <= progress <= 100:
        raise ValueError(f"Row {row_number}: Progress_Percent must be between 0 and 100.")
    task["Progress_Percent"] = progress

    if task["Status"] == "Completed":
        task["Progress_Percent"] = 100

    return task


def load_tasks(csv_path: Path) -> list[dict[str, Any]]:
    """Load and validate the task CSV."""
    if not csv_path.exists():
        raise FileNotFoundError(f"Input CSV not found: {csv_path}")

    with csv_path.open("r", newline="", encoding="utf-8-sig") as file:
        reader = csv.DictReader(file)
        headers = set(reader.fieldnames or [])
        missing = REQUIRED_COLUMNS - headers
        if missing:
            raise ValueError(f"CSV is missing required columns: {', '.join(sorted(missing))}")

        tasks = [clean_task(row, index) for index, row in enumerate(reader, start=2)]

    if not tasks:
        raise ValueError("The CSV contains no task records.")

    task_ids = [task["Task_ID"] for task in tasks]
    if len(task_ids) != len(set(task_ids)):
        raise ValueError("Task_ID values must be unique.")

    return tasks


def week_start(day: date) -> date:
    """Return Monday for the week containing day."""
    return day - timedelta(days=day.weekday())


def build_workbook(tasks: list[dict[str, Any]], output_path: Path) -> None:
    """Create the formatted Excel workbook, formulas, summary tables and charts."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(str(output_path))
    workbook.set_properties(
        {
            "title": "Operations Dashboard & Weekly Reporting Tracker",
            "subject": "Task tracking, deadline monitoring and weekly reporting",
            "author": "Operations Reporting Tracker",
            "comments": "Generated from tasks.csv using Python and XlsxWriter.",
        }
    )

    dashboard = workbook.add_worksheet("Dashboard")
    data_sheet = workbook.add_worksheet("Task_Data")
    summary = workbook.add_worksheet("Weekly_Summary")

    # Theme and cell formats.
    navy = "#17365D"
    blue = "#D9EAF7"
    light_gray = "#F3F6F9"
    green = "#E2F0D9"
    red = "#FCE4D6"
    amber = "#FFF2CC"
    white = "#FFFFFF"

    title_fmt = workbook.add_format({"bold": True, "font_size": 18, "font_color": white, "bg_color": navy, "align": "left", "valign": "vcenter"})
    subtitle_fmt = workbook.add_format({"font_size": 10, "font_color": "#44546A", "italic": True})
    section_fmt = workbook.add_format({"bold": True, "font_size": 12, "font_color": white, "bg_color": navy, "align": "left", "valign": "vcenter"})
    header_fmt = workbook.add_format({"bold": True, "font_color": white, "bg_color": navy, "border": 0, "text_wrap": True, "valign": "vcenter"})
    body_fmt = workbook.add_format({"font_color": "#202124", "valign": "vcenter"})
    date_fmt = workbook.add_format({"num_format": "dd-mmm-yyyy", "valign": "vcenter"})
    percent_fmt = workbook.add_format({"num_format": '0"%"', "align": "center", "valign": "vcenter"})
    integer_fmt = workbook.add_format({"num_format": "0", "align": "center", "valign": "vcenter"})
    kpi_label_fmt = workbook.add_format({"bold": True, "font_color": navy, "bg_color": blue, "align": "center", "valign": "vcenter", "border": 1, "border_color": "#B4C7E7"})
    kpi_value_fmt = workbook.add_format({"bold": True, "font_size": 21, "font_color": navy, "bg_color": light_gray, "align": "center", "valign": "vcenter", "border": 1, "border_color": "#B4C7E7"})
    kpi_percent_fmt = workbook.add_format({"bold": True, "font_size": 21, "font_color": navy, "bg_color": light_gray, "align": "center", "valign": "vcenter", "border": 1, "border_color": "#B4C7E7", "num_format": "0%"})
    small_note_fmt = workbook.add_format({"font_size": 9, "font_color": "#666666", "italic": True, "text_wrap": True})
    overdue_fmt = workbook.add_format({"bg_color": red, "font_color": "#9C0006"})
    completed_fmt = workbook.add_format({"bg_color": green, "font_color": "#006100"})
    blocked_fmt = workbook.add_format({"bg_color": amber, "font_color": "#9C6500"})
    table_header = [{"header": label} for label in [
        "Task_ID", "Task_Name", "Owner", "Department", "Priority", "Status",
        "Start_Date", "Due_Date", "Completion_Date", "Progress_Percent", "Notes"
    ]]

    # ------------------------------ Task data ------------------------------
    columns = [
        "Task_ID", "Task_Name", "Owner", "Department", "Priority", "Status",
        "Start_Date", "Due_Date", "Completion_Date", "Progress_Percent", "Notes"
    ]
    table_data = []
    for task in tasks:
        table_data.append([
            task["Task_ID"], task["Task_Name"], task["Owner"], task["Department"],
            task["Priority"], task["Status"],
            datetime.combine(task["Start_Date"], datetime.min.time()) if task["Start_Date"] else "",
            datetime.combine(task["Due_Date"], datetime.min.time()) if task["Due_Date"] else "",
            datetime.combine(task["Completion_Date"], datetime.min.time()) if task["Completion_Date"] else "",
            task["Progress_Percent"], task["Notes"],
        ])

    last_data_row = len(tasks)  # Excel row number of the last record; header is row 1.
    data_sheet.add_table(0, 0, last_data_row, len(columns) - 1, {
        "name": "TaskTable",
        "style": "Table Style Medium 2",
        "columns": table_header,
        "data": table_data,
        "autofilter": True,
    })
    data_sheet.freeze_panes(1, 0)
    data_sheet.set_row(0, 28)
    data_sheet.set_column("A:A", 12, body_fmt)
    data_sheet.set_column("B:B", 30, body_fmt)
    data_sheet.set_column("C:D", 18, body_fmt)
    data_sheet.set_column("E:F", 15, body_fmt)
    data_sheet.set_column("G:I", 16, date_fmt)
    data_sheet.set_column("J:J", 16, percent_fmt)
    data_sheet.set_column("K:K", 38, body_fmt)
    data_sheet.data_validation(1, 4, last_data_row, 4, {"validate": "list", "source": VALID_PRIORITIES})
    data_sheet.data_validation(1, 5, last_data_row, 5, {"validate": "list", "source": VALID_STATUSES})
    data_sheet.conditional_format(1, 5, last_data_row, 5, {"type": "text", "criteria": "containing", "value": "Completed", "format": completed_fmt})
    data_sheet.conditional_format(1, 5, last_data_row, 5, {"type": "text", "criteria": "containing", "value": "Blocked", "format": blocked_fmt})
    data_sheet.conditional_format(1, 7, last_data_row, 7, {
        "type": "formula",
        "criteria": '=AND($H2<TODAY(),$F2<>"Completed",$H2<>"")',
        "format": overdue_fmt,
    })

    # ------------------------------ Summaries ------------------------------
    status_counts = Counter(task["Status"] for task in tasks)
    owner_counts = Counter(task["Owner"] or "Unassigned" for task in tasks)
    today = date.today()
    overdue_count = sum(
        1 for task in tasks
        if task["Due_Date"] and task["Due_Date"] < today and task["Status"] != "Completed"
    )
    completed_count = status_counts.get("Completed", 0)
    total_count = len(tasks)
    completion_rate = completed_count / total_count if total_count else 0

    summary.merge_range("A1:F1", "WEEKLY REPORTING SUMMARY", title_fmt)
    summary.set_row(0, 32)
    summary.write("A3", "Status", header_fmt)
    summary.write("B3", "Task Count", header_fmt)
    for row_index, status in enumerate(VALID_STATUSES, start=3):
        summary.write(row_index, 0, status, body_fmt)
        summary.write_formula(row_index, 1, f'=COUNTIF(Task_Data!$F$2:$F${last_data_row + 1},A{row_index + 1})', integer_fmt, status_counts.get(status, 0))

    summary.write("D3", "Owner", header_fmt)
    summary.write("E3", "Task Count", header_fmt)
    sorted_owners = sorted(owner_counts)
    for row_index, owner in enumerate(sorted_owners, start=3):
        summary.write(row_index, 3, owner, body_fmt)
        summary.write_formula(row_index, 4, f'=COUNTIF(Task_Data!$C$2:$C${last_data_row + 1},D{row_index + 1})', integer_fmt, owner_counts[owner])

    # Last eight Monday-starting weeks, including the current week.
    current_monday = week_start(today)
    week_starts = [current_monday - timedelta(weeks=offset) for offset in reversed(range(8))]
    weekly_completed: dict[date, int] = defaultdict(int)
    for task in tasks:
        if task["Completion_Date"]:
            weekly_completed[week_start(task["Completion_Date"])] += 1

    summary.write("A11", "Week Starting", header_fmt)
    summary.write("B11", "Completed Tasks", header_fmt)
    for row_index, monday in enumerate(week_starts, start=11):
        summary.write_datetime(row_index, 0, datetime.combine(monday, datetime.min.time()), date_fmt)
        summary.write_number(row_index, 1, weekly_completed.get(monday, 0), integer_fmt)

    summary.set_column("A:A", 20)
    summary.set_column("B:B", 17)
    summary.set_column("D:D", 22)
    summary.set_column("E:E", 15)
    summary.freeze_panes(3, 0)

    # ------------------------------- Dashboard -----------------------------
    dashboard.merge_range("A1:H1", "OPERATIONS DASHBOARD & WEEKLY REPORTING TRACKER", title_fmt)
    dashboard.set_row(0, 34)
    dashboard.merge_range("A2:H2", f"Last generated: {datetime.now():%d %b %Y, %I:%M %p}", subtitle_fmt)

    kpis = [
        ("A4:B4", "A5:B6", "TOTAL TASKS", f"=COUNTA(Task_Data!$A$2:$A${last_data_row + 1})", total_count, kpi_value_fmt),
        ("C4:D4", "C5:D6", "COMPLETED", f'=COUNTIF(Task_Data!$F$2:$F${last_data_row + 1},"Completed")', completed_count, kpi_value_fmt),
        ("E4:F4", "E5:F6", "OVERDUE", f'=COUNTIFS(Task_Data!$H$2:$H${last_data_row + 1},"<"&TODAY(),Task_Data!$F$2:$F${last_data_row + 1},"<>Completed",Task_Data!$A$2:$A${last_data_row + 1},"<>")', overdue_count, kpi_value_fmt),
        ("G4:H4", "G5:H6", "COMPLETION RATE", "=IFERROR(C5/A5,0)", completion_rate, kpi_percent_fmt),
    ]
    for label_range, value_range, label, formula, cached_value, value_fmt in kpis:
        dashboard.merge_range(label_range, label, kpi_label_fmt)
        dashboard.merge_range(value_range, "", value_fmt)
        cell = value_range.split(":")[0]
        dashboard.write_formula(cell, formula, value_fmt, cached_value)

    dashboard.merge_range("A8:H8", "REPORTING SNAPSHOT", section_fmt)
    dashboard.write("A9", "Metric", header_fmt)
    dashboard.write("B9", "Value", header_fmt)
    dashboard.write("A10", "In Progress", body_fmt)
    dashboard.write_formula("B10", f'=COUNTIF(Task_Data!$F$2:$F${last_data_row + 1},"In Progress")', integer_fmt, status_counts.get("In Progress", 0))
    dashboard.write("A11", "Not Started", body_fmt)
    dashboard.write_formula("B11", f'=COUNTIF(Task_Data!$F$2:$F${last_data_row + 1},"Not Started")', integer_fmt, status_counts.get("Not Started", 0))
    dashboard.write("A12", "Blocked", body_fmt)
    dashboard.write_formula("B12", f'=COUNTIF(Task_Data!$F$2:$F${last_data_row + 1},"Blocked")', integer_fmt, status_counts.get("Blocked", 0))
    dashboard.write("A13", "Due in next 7 days", body_fmt)
    due_next_week = sum(1 for task in tasks if task["Due_Date"] and today <= task["Due_Date"] <= today + timedelta(days=7) and task["Status"] != "Completed")
    dashboard.write_formula("B13", f'=COUNTIFS(Task_Data!$H$2:$H${last_data_row + 1},">="&TODAY(),Task_Data!$H$2:$H${last_data_row + 1},"<="&TODAY()+7,Task_Data!$F$2:$F${last_data_row + 1},"<>Completed")', integer_fmt, due_next_week)
    dashboard.merge_range("A16:H17", "How to refresh: update tasks.csv, save it, then run the Python script again. The workbook will be rebuilt with refreshed KPIs, summaries and charts.", small_note_fmt)

    # Status chart.
    status_chart = workbook.add_chart({"type": "doughnut"})
    status_chart.add_series({
        "name": "Tasks by Status",
        "categories": "=Weekly_Summary!$A$4:$A$7",
        "values": "=Weekly_Summary!$B$4:$B$7",
        "data_labels": {"percentage": True, "category": True},
    })
    status_chart.set_title({"name": "Tasks by Status"})
    status_chart.set_legend({"position": "bottom"})
    status_chart.set_hole_size(58)
    status_chart.set_size({"width": 470, "height": 280})
    dashboard.insert_chart("D9", status_chart)

    # Owner chart.
    if sorted_owners:
        owner_chart = workbook.add_chart({"type": "bar"})
        owner_chart.add_series({
            "name": "Tasks by Owner",
            "categories": f"=Weekly_Summary!$D$4:$D${3 + len(sorted_owners)}",
            "values": f"=Weekly_Summary!$E$4:$E${3 + len(sorted_owners)}",
            "data_labels": {"value": True},
        })
        owner_chart.set_title({"name": "Tasks by Owner"})
        owner_chart.set_x_axis({"name": "Number of Tasks", "major_gridlines": {"visible": False}})
        owner_chart.set_y_axis({"name": "Owner"})
        owner_chart.set_legend({"none": True})
        owner_chart.set_size({"width": 470, "height": 280})
        dashboard.insert_chart("D24", owner_chart)

    weekly_chart = workbook.add_chart({"type": "line"})
    weekly_chart.add_series({
        "name": "Completed Tasks",
        "categories": "=Weekly_Summary!$A$12:$A$19",
        "values": "=Weekly_Summary!$B$12:$B$19",
        "marker": {"type": "circle", "size": 6},
        "data_labels": {"value": True},
    })
    weekly_chart.set_title({"name": "Weekly Task Completion"})
    weekly_chart.set_x_axis({"name": "Week Starting", "date_axis": True, "num_format": "dd-mmm"})
    weekly_chart.set_y_axis({"name": "Completed Tasks", "major_gridlines": {"visible": True}})
    weekly_chart.set_legend({"none": True})
    weekly_chart.set_size({"width": 470, "height": 280})
    dashboard.insert_chart("A19", weekly_chart)

    dashboard.set_column("A:B", 19)
    dashboard.set_column("C:C", 3)
    dashboard.set_column("D:H", 15)
    dashboard.freeze_panes(3, 0)
    dashboard.set_landscape()
    dashboard.fit_to_pages(1, 1)
    dashboard.print_area("A1:H40")

    workbook.close()


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate an Excel operations dashboard from a CSV task tracker.")
    parser.add_argument("--input", default="tasks.csv", help="Path to source task CSV (default: tasks.csv).")
    parser.add_argument("--output", default="operations_dashboard.xlsx", help="Output Excel workbook path.")
    args = parser.parse_args()

    input_path = Path(args.input).expanduser().resolve()
    output_path = Path(args.output).expanduser().resolve()

    try:
        tasks = load_tasks(input_path)
        build_workbook(tasks, output_path)
    except (OSError, ValueError, xlsxwriter.exceptions.XlsxWriterException) as error:
        raise SystemExit(f"Error: {error}") from error

    print(f"Dashboard created successfully: {output_path}")
    print(f"Tasks included: {len(tasks)}")


if __name__ == "__main__":
    main()

