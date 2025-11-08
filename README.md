# Timesheet Management System

Automated Jira integration for timesheet generation and task tracking.

## Features

- Fetches tasks from Jira BPLG sprint
- Generates monthly timesheets with automatic date/day population
- Tracks task activity based on Jira status changes
- Creates separate Excel sheets for each month
- Professional formatting with color-coded headers

## Files

### 1. main.py
Syncs Jira tasks to Excel for current sprint tracking.

**Output:** `jira_tasks.xlsx`

**Usage:**
```bash
python main.py
```
https://id.atlassian.com/manage-profile/security/api-tokens

use this to generate jira token

**What it does:**
- Fetches all issues from active BPLG sprint
- Retrieves Key, Summary, Status, Story Points, Assignee, Priority, Date Created, URL
- Syncs with existing Excel (add/update/delete)

---

### 2. timesheet_generator.py
Generates monthly timesheets based on when tasks were actually worked on.

**Output:** `timesheet.xlsx` (with separate sheet per month)

**Usage:**
```bash
# Generate for current month
python timesheet_generator.py

# Generate for specific month
python timesheet_generator.py 2025 10  # October 2025
python timesheet_generator.py 2025 11  # November 2025
```

**What it does:**
- Generates all dates for the month with day names and week numbers
- Marks weekends as "Week Holiday"
- Analyzes Jira changelog to determine when tasks were worked on
- Only includes tasks on dates they were actually In Progress or updated
- Leaves working days blank if no tasks were active
- Fills default hours: 10:00 AM - 7:00 PM (8 hours)

**Timesheet Format:**
| Week | Date | Day | Start Time | End Time | Hours Worked | Description |
|------|------|-----|------------|----------|--------------|-------------|
| Week 1 | 01-Nov-25 | Sat | | | | Week Holiday |
| | 03-Nov-25 | Mon | 10:00 AM | 7:00 PM | 8.00 | Task1; Task2; Task3 |
| | 04-Nov-25 | Tue | | | | (blank - no work) |

---

## Configuration

### Environment Variables (.env)
```
JIRA_BASE_URL=https://your-domain.atlassian.net
JIRA_EMAIL=your-email@example.com
JIRA_API_TOKEN=your_jira_api_token_here
JIRA_PROJECT_KEY=PROJECT
```

### Current Settings (Hardcoded)
- **Project:** HA
- **Sprint Keyword:** BPLG
- **Default Hours:** 10:00 AM - 7:00 PM (8 hours)
- **Story Points Field:** customfield_10031

---

## Setup

1. Install dependencies:
```bash
pip install -r requirements.txt
```

2. Run task sync:
```bash
python main.py
```

3. Generate timesheet:
```bash
python timesheet_generator.py
```

---

## Task Inclusion Logic

Tasks appear in timesheet only when:
- Status changed to "In Progress", "Done", "Completed", "Closed", or "Resolved" on that date
- OR task was updated on that date while in one of those statuses

Days with no task activity remain blank (no time/description filled).

---

## Output Files

- `jira_tasks.xlsx` - Current sprint tasks with all details
- `timesheet.xlsx` - Monthly timesheets (one sheet per month)
  - Example sheets: November_2025, October_2025

---

## Notes

- Timesheet generator fetches changelog for each issue (may take time for large sprints)
- Multiple months can coexist in the same Excel file
- Weekend detection: Saturday & Sunday marked as "Week Holiday"
- Week numbers calculated from start of month
