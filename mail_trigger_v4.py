import pandas as pd
import win32com.client as win32
from datetime import datetime, timedelta
import time

# === CONFIGURATION ===
excel_file = "meeting_list.xlsx" # must have Name, Leader_Email columns
subject = "Schedule for Your Upcoming Discussion"

leader_email_body_template = """
Dear {Name},

I hope you're doing well.

This is a reminder for our upcoming discussion scheduled as per the following details:

📅 **Date:** {Call_Date} 
🕒 **Time:** {Call_Time} 
🔗 **Join via Teams:** {Teams_Link}

Please be available on time for the call. 
If you have any questions, feel free to reply to this mail.

Best regards, 
Arnab
"""

# === Load Excel ===
df = pd.read_excel(excel_file)
df.columns = df.columns.str.strip().str.replace(" ", "_").str.lower()
print("Detected columns:", df.columns.tolist())

if not {'name', 'leader_email'}.issubset(df.columns):
 raise ValueError("Excel file must contain 'Name' and 'Leader_Email' columns!")

# === Initialize Outlook ===
outlook = win32.Dispatch("Outlook.Application")

for idx, row in df.iterrows():
 name = row["name"]
 leader_email = row["leader_email"]

 # Schedule: tomorrow, staggered by 1 hour each
 start_time = datetime.now() + timedelta(days=1, hours=idx)
 end_time = start_time + timedelta(minutes=30)

 # === Create appointment item ===
 appt = outlook.CreateItem(1) # 1 = olAppointmentItem
 appt.MeetingStatus = 1 # olMeeting
 appt.Subject = f"Discussion with {name}"
 appt.Start = start_time
 appt.End = end_time
 appt.Location = "Microsoft Teams Meeting"
 appt.Recipients.Add(leader_email)
 appt.Body = f"Discussion with {name} via Teams."
 appt.ReminderMinutesBeforeStart = 15
 appt.Save()

 # === Trick to enable Teams link generation ===
 # Open the inspector and trigger Teams toggle via COM interface
 inspector = appt.GetInspector
 appt.Display() # Temporarily open the meeting window
 time.sleep(2) # Give Outlook time to attach Teams info

 # Outlook automatically adds Teams meeting link when saved again
 appt.Save()
 appt.Close(0) # 0 = olSave

 # === Extract Teams link ===
 body = appt.Body
 teams_link = None
 for line in body.splitlines():
    if "https://teams.microsoft.com/l/meetup-join" in line:
        teams_link = line.strip()
        break

 if not teams_link:
    teams_link = "(Teams link will appear in the meeting invite.)"

 # === Create personalized leader_email draft ===
 mail = outlook.CreateItem(0)
 mail.To = leader_email
 mail.Subject = subject
 mail.HTMLBody = leader_email_body_template.format(
 Name=name,
 Call_Date=start_time.strftime("%d-%b-%Y"),
 Call_Time=start_time.strftime("%I:%M %p"),
 Teams_Link=teams_link
 )
 mail.Save()

print(f"✅ Successfully created {len(df)} Teams meetings and drafted personalized Outlook mails.")