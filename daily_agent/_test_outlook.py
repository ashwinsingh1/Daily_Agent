import sys, traceback
sys.path.insert(0, 'daily_agent')

import pythoncom
import win32com.client
pythoncom.CoInitialize()

# Test 1 - basic connection
try:
    app = win32com.client.GetActiveObject("Outlook.Application")
    ns = app.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)
    print("Inbox OK, count:", inbox.Items.Count)
except Exception as e:
    traceback.print_exc()

# Test 2 - calendar with Restrict
try:
    cal = ns.GetDefaultFolder(9)
    items = cal.Items
    items.IncludeRecurrences = True
    items.Sort("[Start]")
    from datetime import datetime
    today = datetime.now().date()
    start_str = today.strftime("%m/%d/%Y 12:00 AM")
    end_str   = today.strftime("%m/%d/%Y 11:59 PM")
    restriction = "[Start] >= '" + start_str + "' AND [Start] <= '" + end_str + "'"
    restricted = items.Restrict(restriction)
    count = 0
    for item in restricted:
        count += 1
        print("Event:", item.Subject)
    print("Total today:", count)
except Exception as e:
    traceback.print_exc()

# Test 3 - briefing module
try:
    from briefing import generate_briefing
    b = generate_briefing()
    print("email_error:", b["email_error"])
    print("calendar_error:", b["calendar_error"])
    print("emails:", len(b["unread_emails"]), "  events:", len(b["today_events"]))
except Exception as e:
    traceback.print_exc()
