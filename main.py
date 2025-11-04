import requests
import pandas as pd
import os
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# Notion API details
NOTION_API_URL = "https://api.notion.com/v1/databases/687dba9f53d44912ab1c5b6e637aed90/query"
NOTION_API_KEY = os.getenv("NOTION_API_KEY")

if not NOTION_API_KEY:
    print("❌ Error: NOTION_API_KEY not found in environment variables")
    print("Please create a .env file with: NOTION_API_KEY=your_api_key_here")
    exit(1)

# Excel file name
EXCEL_FILE = "notion_tasks.xlsx"

# Headers for Notion API
headers = {
    "Authorization": f"Bearer {NOTION_API_KEY}",
    "Content-Type": "application/json",
    "Notion-Version": "2022-06-28"
}

# Step 1: Query the database
try:
    response = requests.post(NOTION_API_URL, headers=headers, timeout=10)
    response.raise_for_status()
    data = response.json()
except requests.exceptions.RequestException as e:
    print(f"❌ Error connecting to Notion API: {e}")
    exit(1)
except ValueError as e:
    print(f"❌ Error parsing API response: {e}")
    exit(1)

# Step 2: Extract relevant fields
records = []
if "results" not in data:
    print("❌ Error: No 'results' field in API response")
    exit(1)

for page in data["results"]:
    try:
        name = ""
        status = ""
        date_created = ""

        # Get properties safely
        properties = page.get("properties", {})

        # Date Created field
        if "Date Created" in properties and properties["Date Created"].get("created_time"):
            date_created = properties["Date Created"]["created_time"]

        # Name field
        if "Name" in properties and properties["Name"].get("title"):
            title = properties["Name"]["title"]
            if title and len(title) > 0:
                name = title[0].get("plain_text", "")

        # Status field
        if "Status" in properties and properties["Status"].get("select"):
            status_field = properties["Status"]["select"]
            status = status_field.get("name", "")

        records.append({
            "Name": name,
            "Status": status,
            "Date Created": date_created,
            "URL": page.get("url", "")
        })
    except Exception as e:
        print(f"⚠️ Warning: Skipping page due to error: {e}")
        continue

# Step 3: Convert to DataFrame
df = pd.DataFrame(records)

# Step 4: Save or update Excel - Sync with API response
try:
    existing_df = pd.read_excel(EXCEL_FILE)

    # Create a DataFrame from new API data
    new_df = pd.DataFrame(records)

    # Get the names from API response
    api_names = set(new_df["Name"].tolist())

    # Delete records not in API response
    existing_df = existing_df[existing_df["Name"].isin(api_names)]

    # Update existing records and add new ones
    # Use merge with indicator to identify new vs existing
    merged_df = existing_df.merge(new_df, on="Name", how="outer", indicator=True, suffixes=("_old", "_new"))

    # For existing records (both), update with new data
    # For new records (right_only), add them
    final_df = pd.DataFrame()
    final_df["Name"] = merged_df["Name"]
    final_df["Status"] = merged_df["Status_new"].fillna(merged_df["Status_old"])
    final_df["Date Created"] = merged_df["Date Created_new"].fillna(merged_df["Date Created_old"])
    final_df["URL"] = merged_df["URL_new"].fillna(merged_df["URL_old"])

    final_df.to_excel(EXCEL_FILE, index=False)

    # Count operations
    added = (merged_df["_merge"] == "right_only").sum()
    updated = (merged_df["_merge"] == "both").sum()
    deleted = len(existing_df) - len(final_df) if len(existing_df) > len(final_df) else 0

    print(f"✅ Excel synced: {added} added, {updated} updated, {deleted} deleted.")

except FileNotFoundError:
    # Create new Excel file only if it doesn't exist
    df.to_excel(EXCEL_FILE, index=False)
    print("📘 New Excel created with Notion data.")
