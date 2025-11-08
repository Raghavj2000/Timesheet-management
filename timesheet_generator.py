import requests
import pandas as pd
import os
from dotenv import load_dotenv
from requests.auth import HTTPBasicAuth
from datetime import datetime, timedelta
import calendar
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

# Load environment variables
load_dotenv()

# Jira API details - Hardcoded for now (MOVE TO .env FILE LATER!)
JIRA_BASE_URL = "https://tvsmotorcompany.atlassian.net"
JIRA_EMAIL = "raghavendra.j@tvsmotor.com"
JIRA_API_TOKEN = "ATATT3xFfGF00fZr2M5n2UjDbVxX8LZ-jWK8igwgfBe5FBrmQU2qrurgjIGZeAwxNOGT7dBnsePMotynxVaF3t-RSrz7_tcp-VXc4v3v-KSrfBSnXIMzVUyYDCfCiZagjPoybSYTxRFlBREG2gguwIJusGswncS4uNfr--uxxYVNceytyG551_4=0740F169"
JIRA_PROJECT_KEY = "HA"
JIRA_SPRINT_KEYWORD = "BPLG"

# Excel file name
TIMESHEET_FILE = "timesheet.xlsx"

# Default work hours
DEFAULT_START_TIME = "10:00 AM"
DEFAULT_END_TIME = "7:00 PM"
DEFAULT_HOURS = 8.00

# Employee details (customize these)
EMPLOYEE_NAME = "Raghavendra J"
COMPANY_NAME = "ZiniosEdge Software Technologies Pvt Ltd"
CLIENT_NAME = "TVS Motors"
LOCATION = "Bangalore"
CONTACT_NO = "9113208407"  # Update with actual contact number

# Authentication
auth = HTTPBasicAuth(JIRA_EMAIL, JIRA_API_TOKEN)
headers = {
    "Accept": "application/json",
    "Content-Type": "application/json"
}

def get_week_number(date):
    """Calculate week number within the month"""
    first_day = date.replace(day=1)
    days_from_start = (date - first_day).days
    return (days_from_start // 7) + 1

def is_weekend(date):
    """Check if date is Saturday or Sunday"""
    return date.weekday() in [5, 6]  # 5=Saturday, 6=Sunday

def get_jira_issues_with_changelog(sprint_id):
    """Fetch Jira issues and their changelogs"""
    print("\nFetching Jira issues...")

    jql = f'project = {JIRA_PROJECT_KEY} AND assignee = currentUser() AND sprint = {sprint_id} ORDER BY created DESC'

    payload = {
        "jql": jql,
        "maxResults": 500,
        "fields": ["summary", "status", "created", "updated", "customfield_10031"]
    }

    url = f"{JIRA_BASE_URL.rstrip('/')}/rest/api/3/search/jql"
    response = requests.post(url, headers=headers, auth=auth, json=payload, timeout=30)
    response.raise_for_status()

    data = response.json()
    issues = data.get('issues', [])

    print(f"[OK] Retrieved {len(issues)} issues")
    print("[OK] Fetching changelog for each issue...")

    # Fetch changelog for each issue
    for issue in issues:
        issue_key = issue['key']
        changelog_url = f"{JIRA_BASE_URL.rstrip('/')}/rest/api/3/issue/{issue_key}?expand=changelog"

        try:
            changelog_response = requests.get(changelog_url, headers=headers, auth=auth, timeout=10)
            changelog_response.raise_for_status()
            changelog_data = changelog_response.json()
            issue['changelog'] = changelog_data.get('changelog', {})
        except Exception as e:
            print(f"[WARN] Could not fetch changelog for {issue_key}: {e}")
            issue['changelog'] = {}

    print(f"[OK] Retrieved changelog for {len(issues)} issues")
    return issues

def parse_jira_date(date_str):
    """Parse Jira date format to Python datetime"""
    if not date_str:
        return None
    try:
        # Jira format: 2025-10-29T12:33:49.517Z
        return datetime.strptime(date_str.split('.')[0], "%Y-%m-%dT%H:%M:%S").date()
    except:
        return None

def get_issue_status_by_date(issue, target_date):
    """Get the status of an issue on a specific date by analyzing changelog"""
    changelog = issue.get('changelog', {})
    histories = changelog.get('histories', [])

    current_status = issue['fields']['status']['name']
    created_date = parse_jira_date(issue['fields']['created'])
    updated_date = parse_jira_date(issue['fields'].get('updated'))

    # If issue was created after target date, it didn't exist yet
    if created_date and created_date > target_date:
        return None

    # Build complete status history
    status_changes = []
    for history in histories:
        change_date = parse_jira_date(history.get('created'))
        if not change_date:
            continue

        for item in history.get('items', []):
            if item.get('field') == 'status':
                status_changes.append({
                    'date': change_date,
                    'from': item.get('fromString'),
                    'to': item.get('toString')
                })

    # Sort by date (oldest first)
    status_changes.sort(key=lambda x: x['date'])

    # Determine status on target date by walking through changes
    status_on_date = None

    # Start with the first status (from the first change or created status)
    if status_changes:
        # Work backwards from current status
        for change in reversed(status_changes):
            if change['date'] <= target_date:
                status_on_date = change['to']
                break
            elif change['date'] > target_date:
                status_on_date = change['from']

        # If all changes are after target date, use the 'from' of first change
        if status_on_date is None and status_changes:
            if status_changes[0]['date'] > target_date:
                status_on_date = status_changes[0]['from']
    else:
        # No status changes, use current status if created before or on target date
        if created_date and created_date <= target_date:
            status_on_date = current_status

    return status_on_date

def was_task_worked_on(issue, target_date):
    """Check if task was actively worked on this date

    Logic:
    1. If task was moved to 'In Progress' on this date -> YES (work started)
    2. If task was 'In Progress' on this date AND had any updates -> YES (work continued)
    3. If task was moved from 'In Progress' to 'Done' on this date -> NO (completed, not worked)
       Instead, it should be marked on the date it was set to 'In Progress'
    """
    changelog = issue.get('changelog', {})
    histories = changelog.get('histories', [])

    # Track when task was moved TO "In Progress"
    moved_to_in_progress_date = None
    moved_to_done_date = None

    for history in histories:
        change_date = parse_jira_date(history.get('created'))
        if not change_date:
            continue

        for item in history.get('items', []):
            if item.get('field') == 'status':
                to_status = item.get('toString')

                # Track when task was moved to In Progress
                if to_status == 'In Progress':
                    if not moved_to_in_progress_date or change_date < moved_to_in_progress_date:
                        moved_to_in_progress_date = change_date

                # Track when task was completed
                if to_status in ['Done', 'Completed', 'Closed', 'Resolved']:
                    if not moved_to_done_date or change_date < moved_to_done_date:
                        moved_to_done_date = change_date

    # MAIN LOGIC: Task was worked on if it was moved to "In Progress" on target_date
    if moved_to_in_progress_date and moved_to_in_progress_date == target_date:
        return True

    # Additional: If task is still In Progress and being actively updated
    status_on_date = get_issue_status_by_date(issue, target_date)
    if status_on_date == 'In Progress':
        # Check if there was any activity on this date (updates, comments, etc.)
        updated_date = parse_jira_date(issue['fields'].get('updated'))

        # If task was updated on this date while In Progress
        if updated_date and updated_date == target_date:
            return True

        # Check changelog for any activity on this date
        for history in histories:
            change_date = parse_jira_date(history.get('created'))
            if change_date == target_date:
                return True

    return False

def generate_timesheet_for_month(year, month):
    """Generate timesheet data for a specific month"""
    print(f"\nGenerating timesheet for {calendar.month_name[month]} {year}...")

    # Get sprint information
    try:
        board_url = f"{JIRA_BASE_URL.rstrip('/')}/rest/agile/1.0/board"
        board_params = {"projectKeyOrId": JIRA_PROJECT_KEY}
        board_response = requests.get(board_url, headers=headers, auth=auth, params=board_params, timeout=10)
        board_response.raise_for_status()
        boards = board_response.json().get('values', [])

        if not boards:
            print("[ERROR] No boards found")
            return None

        board_id = boards[0]['id']

        # Get active sprints
        sprint_url = f"{JIRA_BASE_URL.rstrip('/')}/rest/agile/1.0/board/{board_id}/sprint"
        sprint_params = {"state": "active"}
        sprint_response = requests.get(sprint_url, headers=headers, auth=auth, params=sprint_params, timeout=10)
        sprint_response.raise_for_status()
        active_sprints = sprint_response.json().get('values', [])

        # Find sprint with BPLG keyword
        current_sprint = None
        for sprint in active_sprints:
            if JIRA_SPRINT_KEYWORD.upper() in sprint['name'].upper():
                current_sprint = sprint
                break

        if not current_sprint:
            print("[ERROR] Could not find sprint with BPLG keyword")
            return None

        sprint_id = current_sprint['id']
        print(f"[OK] Using sprint: {current_sprint['name']}")

    except Exception as e:
        print(f"[ERROR] Could not fetch sprint: {e}")
        return None

    # Fetch issues with changelog
    issues = get_jira_issues_with_changelog(sprint_id)

    # Generate all dates for the month
    num_days = calendar.monthrange(year, month)[1]
    timesheet_data = []

    for day in range(1, num_days + 1):
        current_date = datetime(year, month, day).date()
        day_name = current_date.strftime('%a')
        week_num = get_week_number(current_date)

        # Prepare row data
        row = {
            'Week': f'Week {week_num}',
            'Date': current_date.strftime('%d-%b-%y'),
            'Day': day_name,
            'Start Time': '',
            'End Time': '',
            'Hours Worked': '',
            'Description': ''
        }

        # Check if weekend
        if is_weekend(current_date):
            row['Description'] = 'Week Holiday'
        else:
            # Get tasks that were actively worked on this date
            tasks_for_day = []

            for issue in issues:
                # Check if task was worked on this specific date
                if was_task_worked_on(issue, current_date):
                    summary = issue['fields']['summary']
                    tasks_for_day.append(summary)

            # If we have tasks, add them
            if tasks_for_day:
                row['Start Time'] = DEFAULT_START_TIME
                row['End Time'] = DEFAULT_END_TIME
                row['Hours Worked'] = DEFAULT_HOURS
                row['Description'] = '; '.join(tasks_for_day)
            # Otherwise leave fields blank (no work done on this day)

        timesheet_data.append(row)

    return timesheet_data

def create_timesheet_excel(year, month, timesheet_data):
    """Create or update Excel file with timesheet data"""
    month_name = calendar.month_name[month]
    sheet_name = f"{month_name}_{year}"

    # Calculate summary statistics
    total_days_in_month = len(timesheet_data)
    working_days = sum(1 for row in timesheet_data if row['Hours Worked'] != '' and row['Description'] != 'Week Holiday')
    weekends = sum(1 for row in timesheet_data if is_weekend(datetime.strptime(row['Date'], '%d-%b-%y').date()))
    absent_days = sum(1 for row in timesheet_data if row['Hours Worked'] == '' and row['Description'] not in ['Week Holiday', ''])
    total_hours = sum(row['Hours Worked'] for row in timesheet_data if row['Hours Worked'] != '')

    # Get first and last day of month
    first_day = timesheet_data[0]['Date']
    last_day = timesheet_data[-1]['Date']

    # Check if file exists
    if os.path.exists(TIMESHEET_FILE):
        print(f"[OK] Updating existing timesheet file...")
        with pd.ExcelWriter(TIMESHEET_FILE, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            # We'll manually create the sheet structure
            pass
    else:
        print(f"[OK] Creating new timesheet file...")
        with pd.ExcelWriter(TIMESHEET_FILE, engine='openpyxl') as writer:
            # Create an empty workbook
            pass

    # Now manually build the sheet with header and footer
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

    if os.path.exists(TIMESHEET_FILE):
        wb = load_workbook(TIMESHEET_FILE)
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
        ws = wb.create_sheet(sheet_name)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name

    # Build complete sheet with header, data, and footer
    build_timesheet_sheet(ws, year, month, timesheet_data, first_day, last_day,
                         total_days_in_month, working_days, absent_days, weekends, total_hours)

    wb.save(TIMESHEET_FILE)
    print(f"[OK] Timesheet saved to {TIMESHEET_FILE} (Sheet: {sheet_name})")

def build_timesheet_sheet(ws, year, month, timesheet_data, first_day, last_day,
                         total_days_in_month, working_days, absent_days, weekends, total_hours):
    """Build the complete timesheet sheet with header, data, and footer"""
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from datetime import datetime

    month_name = calendar.month_name[month]
    current_row = 1

    # Define styles
    bold_font = Font(bold=True)
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")  # Yellow for name/info
    light_blue_fill = PatternFill(start_color="B4C7E7", end_color="B4C7E7", fill_type="solid")  # Light blue for headers
    green_fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")  # Green for holidays
    center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # HEADER SECTION
    # Row 1: Name and Total Days
    ws[f'A{current_row}'] = "Name"
    ws[f'B{current_row}'] = EMPLOYEE_NAME
    ws[f'D{current_row}'] = "Total Days/Month"
    ws[f'F{current_row}'] = month_name
    ws[f'G{current_row}'] = "From"
    ws[f'H{current_row}'] = first_day
    ws[f'A{current_row}'].font = bold_font
    ws[f'B{current_row}'].fill = yellow_fill  # Yellow highlight for name
    ws[f'B{current_row}'].font = bold_font
    ws[f'D{current_row}'].font = bold_font
    ws[f'F{current_row}'].fill = light_blue_fill  # Light blue for month
    ws[f'G{current_row}'].font = bold_font
    current_row += 1

    # Row 2: Company and Total Days Number
    ws[f'A{current_row}'] = "Company"
    ws[f'B{current_row}'] = COMPANY_NAME
    ws[f'F{current_row}'] = total_days_in_month
    ws[f'G{current_row}'] = "To"
    ws[f'H{current_row}'] = last_day
    ws[f'A{current_row}'].font = bold_font
    ws[f'G{current_row}'].font = bold_font
    current_row += 1

    # Row 3: Client and Location
    ws[f'A{current_row}'] = "Client"
    ws[f'B{current_row}'] = CLIENT_NAME
    ws[f'D{current_row}'] = "Location"
    ws[f'F{current_row}'] = LOCATION
    ws[f'G{current_row}'] = "Contact No."
    ws[f'H{current_row}'] = CONTACT_NO
    ws[f'A{current_row}'].font = bold_font
    ws[f'D{current_row}'].font = bold_font
    ws[f'G{current_row}'].font = bold_font
    ws[f'H{current_row}'].fill = yellow_fill  # Yellow highlight for contact
    current_row += 1

    # Empty row
    current_row += 1

    # DATA SECTION HEADER
    data_header_row = current_row
    headers = ['Week', 'Date', 'Day', 'Start Time', 'End Time', 'Hours Worked', 'Description']
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=current_row, column=col_idx, value=header)
        cell.fill = light_blue_fill  # Light blue for column headers
        cell.font = bold_font
        cell.alignment = center_alignment
        cell.border = thin_border
    current_row += 1

    # DATA ROWS
    data_start_row = current_row
    for row_data in timesheet_data:
        ws.cell(row=current_row, column=1, value=row_data['Week'])
        ws.cell(row=current_row, column=2, value=row_data['Date'])
        ws.cell(row=current_row, column=3, value=row_data['Day'])
        ws.cell(row=current_row, column=4, value=row_data['Start Time'])
        ws.cell(row=current_row, column=5, value=row_data['End Time'])
        ws.cell(row=current_row, column=6, value=row_data['Hours Worked'] if row_data['Hours Worked'] != '' else '')
        ws.cell(row=current_row, column=7, value=row_data['Description'] if row_data['Description'] != '' else '')

        # Check if this is a holiday row
        is_holiday = row_data['Description'] in ['Week Holiday', 'National Holiday', 'Festival Holiday']

        # Apply formatting
        for col in range(1, 8):
            cell = ws.cell(row=current_row, column=col)
            cell.border = thin_border

            # Apply green fill for holidays (except Week column)
            if is_holiday and col > 1:  # Skip Week column (col 1)
                cell.fill = green_fill

            if col <= 6:
                cell.alignment = center_alignment
            else:
                cell.alignment = left_alignment

        current_row += 1

    # Empty row before footer
    current_row += 1

    # FOOTER SECTION
    footer_row = current_row

    # Footer headers
    ws[f'A{current_row}'] = "Working Days"
    ws[f'B{current_row}'] = "Absent Days/ Leaves"
    ws[f'C{current_row}'] = "Official Leaves"
    ws[f'D{current_row}'] = "Total Working Hours"
    ws[f'G{current_row}'] = "Total hours"

    for col in ['A', 'B', 'C', 'D', 'G']:
        ws[f'{col}{current_row}'].font = bold_font
        ws[f'{col}{current_row}'].border = thin_border
        ws[f'{col}{current_row}'].alignment = center_alignment
    current_row += 1

    # Second row of footer header
    ws[f'B{current_row}'] = "(Including Sat / Sun)"
    ws[f'B{current_row}'].alignment = center_alignment
    ws[f'B{current_row}'].border = thin_border
    current_row += 1

    # Footer values
    ws[f'A{current_row}'] = working_days
    ws[f'B{current_row}'] = absent_days
    ws[f'C{current_row}'] = weekends
    ws[f'D{current_row}'] = total_hours
    ws[f'G{current_row}'] = total_hours

    for col in ['A', 'B', 'C', 'D', 'G']:
        ws[f'{col}{current_row}'].border = thin_border
        ws[f'{col}{current_row}'].alignment = center_alignment
    current_row += 1

    # Empty row
    current_row += 1

    # Prepared by section
    ws[f'A{current_row}'] = "Prepared By:"
    ws[f'B{current_row}'] = EMPLOYEE_NAME
    ws[f'G{current_row}'] = "Date:"
    ws[f'H{current_row}'] = datetime.now().strftime('%d-%b-%y')
    ws[f'A{current_row}'].font = bold_font
    ws[f'G{current_row}'].font = bold_font

    # Set column widths
    ws.column_dimensions['A'].width = 10  # Week
    ws.column_dimensions['B'].width = 20  # Date/Name
    ws.column_dimensions['C'].width = 8   # Day
    ws.column_dimensions['D'].width = 15  # Start Time
    ws.column_dimensions['E'].width = 15  # End Time
    ws.column_dimensions['F'].width = 15  # Hours Worked
    ws.column_dimensions['G'].width = 80  # Description
    ws.column_dimensions['H'].width = 15  # Additional info

    # Set row heights for data section
    for row in range(data_start_row, data_start_row + len(timesheet_data)):
        ws.row_dimensions[row].height = 30

    # Merge Week cells
    current_week = None
    start_row = data_start_row
    for row in range(data_start_row, data_start_row + len(timesheet_data) + 1):
        if row < data_start_row + len(timesheet_data):
            cell_value = ws.cell(row=row, column=1).value
        else:
            cell_value = None

        if cell_value != current_week:
            if current_week is not None and start_row < row - 1:
                ws.merge_cells(f'A{start_row}:A{row-1}')
            current_week = cell_value
            start_row = row

# Main execution
if __name__ == "__main__":
    import sys

    print("=" * 60)
    print("Jira Timesheet Generator")
    print("=" * 60)

    # Get current date
    now = datetime.now()

    # Parse command line arguments
    if len(sys.argv) == 3:
        try:
            year = int(sys.argv[1])
            month = int(sys.argv[2])
            print(f"\nGenerating timesheet for custom date: {calendar.month_name[month]} {year}")
        except (ValueError, IndexError):
            print("[ERROR] Invalid arguments. Usage: python timesheet_generator.py [YEAR] [MONTH]")
            print("Example: python timesheet_generator.py 2025 10")
            sys.exit(1)
    else:
        # Generate timesheet for current month
        year = now.year
        month = now.month
        print(f"\nGenerating timesheet for current month: {calendar.month_name[month]} {year}")

    timesheet_data = generate_timesheet_for_month(year, month)

    if timesheet_data:
        create_timesheet_excel(year, month, timesheet_data)
        print(f"\n[OK] Timesheet generation completed successfully!")
        print(f"[OK] Total days processed: {len(timesheet_data)}")

        # Count working days with tasks
        import pandas as pd
        df = pd.DataFrame(timesheet_data)
        work_days = df[df['Hours Worked'] != ''].shape[0]
        print(f"[OK] Working days with tasks: {work_days}")
    else:
        print("[ERROR] Failed to generate timesheet")
