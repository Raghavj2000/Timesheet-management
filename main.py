import requests
import pandas as pd
import os
from dotenv import load_dotenv
from requests.auth import HTTPBasicAuth

# Load environment variables
load_dotenv()

# Jira API details - Hardcoded for now (MOVE TO .env FILE LATER!)
JIRA_BASE_URL = "https://tvsmotorcompany.atlassian.net"
JIRA_EMAIL = "raghavendra.j@tvsmotor.com"
JIRA_API_TOKEN = "ATATT3xFfGF00fZr2M5n2UjDbVxX8LZ-jWK8igwgfBe5FBrmQU2qrurgjIGZeAwxNOGT7dBnsePMotynxVaF3t-RSrz7_tcp-VXc4v3v-KSrfBSnXIMzVUyYDCfCiZagjPoybSYTxRFlBREG2gguwIJusGswncS4uNfr--uxxYVNceytyG551_4=0740F169"
JIRA_PROJECT_KEY = "HA"  # Optional: filter by project
JIRA_SPRINT_KEYWORD = "BPLG"  # Keyword to find in active sprint name

# Validate required environment variables
if not JIRA_BASE_URL or not JIRA_EMAIL or not JIRA_API_TOKEN:
    print("[ERROR] Required Jira credentials not found in environment variables")
    print("Please create a .env file with:")
    print("  JIRA_BASE_URL=https://your-domain.atlassian.net")
    print("  JIRA_EMAIL=your-email@example.com")
    print("  JIRA_API_TOKEN=your_api_token")
    print("  JIRA_PROJECT_KEY=PROJECT (optional)")
    exit(1)

# Excel file name
EXCEL_FILE = "jira_tasks.xlsx"

# Jira API endpoint and authentication (using API v2)
auth = HTTPBasicAuth(JIRA_EMAIL, JIRA_API_TOKEN)

# Headers for Jira API
headers = {
    "Accept": "application/json",
    "Content-Type": "application/json"
}

# Step 1: Test authentication and find working endpoint
try:
    # First, test if authentication works with a simple endpoint
    print("Testing Jira authentication...")
    test_url = f"{JIRA_BASE_URL.rstrip('/')}/rest/api/3/myself"
    test_response = requests.get(test_url, headers=headers, auth=auth, timeout=10)

    if test_response.status_code == 200:
        user_info = test_response.json()
        print(f"[OK] Authentication successful! Logged in as: {user_info.get('displayName', 'Unknown')}")
        api_version = "3"
    elif test_response.status_code == 410:
        print("[WARN] API v3 returned 410 (Gone), trying v2...")
        test_url = f"{JIRA_BASE_URL.rstrip('/')}/rest/api/2/myself"
        test_response = requests.get(test_url, headers=headers, auth=auth, timeout=10)
        test_response.raise_for_status()
        user_info = test_response.json()
        print(f"[OK] Authentication successful with API v2! Logged in as: {user_info.get('displayName', 'Unknown')}")
        api_version = "2"
    else:
        test_response.raise_for_status()
        api_version = "3"

except requests.exceptions.RequestException as e:
    print(f"[ERROR] Authentication failed: {e}")
    print("\nPlease check:")
    print("1. Your API token is valid")
    print("2. Your email is correct")
    print("3. You have access to this Jira instance")
    exit(1)

# Step 2: Get current active sprint
try:
    print("\nFetching active sprint information...")

    # First, get the board ID for the project
    board_url = f"{JIRA_BASE_URL.rstrip('/')}/rest/agile/1.0/board"
    board_params = {"projectKeyOrId": JIRA_PROJECT_KEY} if JIRA_PROJECT_KEY else {}

    board_response = requests.get(board_url, headers=headers, auth=auth, params=board_params, timeout=10)
    board_response.raise_for_status()
    boards = board_response.json().get('values', [])

    if not boards:
        print("[WARN] No boards found for this project. Using sprint name filter instead.")
        current_sprint_filter = 'sprint in openSprints()'
    else:
        board_id = boards[0]['id']
        print(f"Found board: {boards[0]['name']} (ID: {board_id})")

        # Get only ACTIVE sprints for this board
        sprint_url = f"{JIRA_BASE_URL.rstrip('/')}/rest/agile/1.0/board/{board_id}/sprint"
        sprint_params = {"state": "active"}

        sprint_response = requests.get(sprint_url, headers=headers, auth=auth, params=sprint_params, timeout=10)
        sprint_response.raise_for_status()
        active_sprints = sprint_response.json().get('values', [])

        if active_sprints:
            print(f"\nActive sprints found:")
            for idx, sprint in enumerate(active_sprints):
                print(f"   {idx+1}. {sprint['name']} (ID: {sprint['id']}, State: {sprint.get('state', 'unknown')})")

            # Find active sprint with BPLG keyword
            current_sprint = None
            if JIRA_SPRINT_KEYWORD:
                for sprint in active_sprints:
                    if sprint.get('state') == 'active' and JIRA_SPRINT_KEYWORD.upper() in sprint['name'].upper():
                        current_sprint = sprint
                        print(f"\n[OK] Found ACTIVE sprint with '{JIRA_SPRINT_KEYWORD}' keyword:")
                        break

            # Fall back to first active sprint if keyword not found
            if not current_sprint and active_sprints:
                current_sprint = active_sprints[0]
                print(f"\n[WARN] No active sprint found with '{JIRA_SPRINT_KEYWORD}', using first active sprint:")

            # If still no sprint, error out
            if not current_sprint:
                print("[ERROR] No active sprints available")
                current_sprint_filter = 'sprint in openSprints()'
            else:
                sprint_id = current_sprint['id']
                sprint_name = current_sprint['name']
                sprint_state = current_sprint.get('state', 'unknown')
                sprint_start = current_sprint.get('startDate', 'N/A')
                sprint_end = current_sprint.get('endDate', 'N/A')

                print(f"   Name: {sprint_name}")
                print(f"   ID: {sprint_id}")
                print(f"   State: {sprint_state}")
                print(f"   Start: {sprint_start}")
                print(f"   End: {sprint_end}")

                current_sprint_filter = f'sprint = {sprint_id}'
        else:
            print("[WARN] No sprints found. Using openSprints() filter.")
            current_sprint_filter = 'sprint in openSprints()'

except requests.exceptions.RequestException as e:
    print(f"[WARN] Could not fetch sprint information: {e}")
    print("Falling back to openSprints() filter...")
    current_sprint_filter = 'sprint in openSprints()'

# Step 3: Query Jira for issues
try:
    # Build JQL query - Filter by current user and active sprint
    jql = ""
    if JIRA_PROJECT_KEY:
       jql = f'project = {JIRA_PROJECT_KEY} AND assignee = currentUser() AND {current_sprint_filter} ORDER BY created DESC'
    else:
        jql = f'assignee = currentUser() AND {current_sprint_filter} ORDER BY created DESC'

    print(f"\nQuerying Jira with JQL: {jql}")

    # Prepare payload for POST request
    # Request specific fields including story points (customfield_10031)
    payload = {
        "jql": jql,
        "maxResults": 500,
        "fields": ["summary", "status", "created", "assignee", "priority", "customfield_10031"]
    }

    # Use the new /search/jql endpoint (required for newer Jira instances)
    JIRA_API_URL = f"{JIRA_BASE_URL.rstrip('/')}/rest/api/3/search/jql"
    print(f"Using endpoint: {JIRA_API_URL} (POST)")

    response = requests.post(JIRA_API_URL, headers=headers, auth=auth, json=payload, timeout=10)
    response.raise_for_status()
    data = response.json()

    # The new endpoint returns data in a slightly different format
    # Check if we have 'values' (new format) or 'issues' (old format)
    issues = data.get('issues') or data.get('values', [])
    print(f"[OK] Successfully retrieved {len(issues)} issues")

    # Debug: print response structure if no issues found
    if len(issues) == 0:
        print("\n[WARN] No issues returned from API")
        print(f"Response keys: {list(data.keys())}")
        print(f"Total results: {data.get('total', 'unknown')}")

    # Normalize the data structure to match the old format
    if 'values' in data:
        data['issues'] = data['values']
except requests.exceptions.RequestException as e:
    print(f"[ERROR] Error connecting to Jira API: {e}")
    exit(1)
except ValueError as e:
    print(f"[ERROR] Error parsing API response: {e}")
    exit(1)

# Step 2: Extract relevant fields from Jira issues
records = []
if "issues" not in data:
    print("[ERROR] No 'issues' field in API response")
    exit(1)

for issue in data["issues"]:
    try:
        # Get issue key (e.g., PROJ-123)
        issue_key = issue.get("key", "")

        # Get fields safely
        fields = issue.get("fields", {})

        # Summary (issue title/name)
        summary = fields.get("summary", "")

        # Status
        status = ""
        if fields.get("status"):
            status = fields["status"].get("name", "")

        # Date Created
        date_created = fields.get("created", "")

        # Assignee
        assignee = ""
        if fields.get("assignee"):
            assignee = fields["assignee"].get("displayName", "")

        # Priority
        priority = ""
        if fields.get("priority"):
            priority = fields["priority"].get("name", "")

        # Story Points - customfield_10031 is the correct field for this Jira instance
        story_points = fields.get("customfield_10031", "")

        # Build issue URL
        issue_url = f"{JIRA_BASE_URL}/jira/software/c/projects/HA/issues/{issue_key}"

        records.append({
            "Key": issue_key,
            "Summary": summary,
            "Status": status,
            "Story Points": story_points,
            "Assignee": assignee,
            "Priority": priority,
            "Date Created": date_created,
            "URL": issue_url
        })
    except Exception as e:
        print(f"[WARN] Skipping issue due to error: {e}")
        continue

# Step 3: Convert to DataFrame
df = pd.DataFrame(records)

# Check if we have any records
if len(records) == 0:
    print("\n[WARN] No issues found matching your criteria.")
    print("This could mean:")
    print("  - No issues assigned to you in the current sprint")
    print("  - The sprint filter didn't match any issues")
    print("  - Try checking your Jira board directly")
    exit(0)

print(f"\nProcessing {len(records)} issues...")

# Step 4: Save or update Excel - Sync with API response
try:
    existing_df = pd.read_excel(EXCEL_FILE)

    # Create a DataFrame from new API data
    new_df = pd.DataFrame(records)

    # Get the issue keys from API response
    api_keys = set(new_df["Key"].tolist())

    # Delete records not in API response
    existing_df = existing_df[existing_df["Key"].isin(api_keys)]

    # Update existing records and add new ones
    # Use merge with indicator to identify new vs existing
    merged_df = existing_df.merge(new_df, on="Key", how="outer", indicator=True, suffixes=("_old", "_new"))

    # For existing records (both), update with new data
    # For new records (right_only), add them
    final_df = pd.DataFrame()
    final_df["Key"] = merged_df["Key"]
    final_df["Summary"] = merged_df["Summary_new"].fillna(merged_df.get("Summary_old", ""))
    final_df["Status"] = merged_df["Status_new"].fillna(merged_df.get("Status_old", ""))

    # Handle Story Points (may not exist in old Excel)
    if "Story Points_new" in merged_df.columns:
        final_df["Story Points"] = merged_df["Story Points_new"].fillna(merged_df.get("Story Points_old", ""))
    else:
        final_df["Story Points"] = ""

    final_df["Assignee"] = merged_df["Assignee_new"].fillna(merged_df.get("Assignee_old", ""))
    final_df["Priority"] = merged_df["Priority_new"].fillna(merged_df.get("Priority_old", ""))
    final_df["Date Created"] = merged_df["Date Created_new"].fillna(merged_df.get("Date Created_old", ""))
    final_df["URL"] = merged_df["URL_new"].fillna(merged_df.get("URL_old", ""))

    final_df.to_excel(EXCEL_FILE, index=False)

    # Count operations
    added = (merged_df["_merge"] == "right_only").sum()
    updated = (merged_df["_merge"] == "both").sum()
    deleted = len(existing_df) - len(final_df) if len(existing_df) > len(final_df) else 0

    print(f"[OK] Excel synced: {added} added, {updated} updated, {deleted} deleted.")

except FileNotFoundError:
    # Create new Excel file only if it doesn't exist
    df.to_excel(EXCEL_FILE, index=False)
    print("[OK] New Excel created with Jira data.")
