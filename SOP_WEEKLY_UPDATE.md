# SOP: Weekly Operations Dashboard Update

## Purpose

To update the task tracker and publish a consistent weekly operations report.

## Weekly Procedure

1. Open `tasks.csv` in Excel or a text editor.
2. Add new tasks and update existing task owners, departments, priorities, statuses and progress percentages.
3. Enter dates using `YYYY-MM-DD`. Leave `Completion_Date` blank until a task is completed.
4. Save the CSV file without changing its column headings.
5. Open a terminal in the project folder and run:

   ```bash
   python operations_dashboard.py
   ```

6. Open `operations_dashboard.xlsx` and review the Dashboard and Weekly_Summary sheets.
7. Check overdue tasks, blocked tasks, upcoming deadlines and task ownership.
8. Save or share the refreshed workbook with the reporting team.

## Data Entry Rules

- Each task must have a unique `Task_ID`.
- Use one of these statuses: `Not Started`, `In Progress`, `Blocked`, `Completed`.
- Use one of these priorities: `Low`, `Medium`, `High`, `Critical`.
- Set progress between 0 and 100. Completed tasks are automatically set to 100% by the script.
- Keep date values in `YYYY-MM-DD` format.

## Expected Output

The refreshed workbook contains an overview dashboard, a filterable task data table and weekly summary tables with charts.
