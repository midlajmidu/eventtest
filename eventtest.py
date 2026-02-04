import requests
from openpyxl import Workbook

EVENTS_LIST_API = "https://riviera.vit.ac.in/api/v1/events/?limit=1000"
EVENT_DETAIL_BASE = "https://riviera.vit.ac.in/api/v1/events"

# Create Excel workbook
wb = Workbook()
ws = wb.active
ws.title = "Event Validation"

# Excel headers
ws.append([
    "S.No",
    "Event Name",
    "PID",
    "PID Link Status",
    "Event Name Status"
])

response = requests.get(EVENTS_LIST_API, timeout=15)
events = response.json().get("events", [])

print(f"\n🔍 Total Events Found: {len(events)}\n")

for i, event in enumerate(events, start=1):
    pid = event.get("pid")
    list_name = event.get("name")


    print(f"{i}. {list_name}")

    pid_status = "PID MISSING"
    name_status = "NOT CHECKED"

    if pid:
        detail_url = f"{EVENT_DETAIL_BASE}/{pid}"
        detail_response = requests.get(detail_url, timeout=10)

        if detail_response.status_code == 200:
            pid_status = "WORKING"
            print("   ✅ PID LINK WORKING")

            detail_name = detail_response.json().get("name")
            if list_name == detail_name:
                name_status = "MATCHED"
                print("   ✅ EVENT NAME MATCHED")
            else:
                name_status = "MISMATCH"
                print("   ❌ EVENT NAME MISMATCH")
        else:
            pid_status = f"FAILED ({detail_response.status_code})"
            print("   ❌ PID LINK NOT WORKING")

    # Write SAME result to Excel
    ws.append([
        i,
        list_name,
        pid,
        pid_status,
        name_status
    ])

    print()

# Save Excel file
file_name = "Event_API_Validation_Output.xlsx"
wb.save(file_name)

print(f"📁 Excel exported successfully: {file_name}")
