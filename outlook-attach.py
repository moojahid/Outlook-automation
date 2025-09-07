import win32com.client
import os
from datetime import datetime, timedelta

# ==============================
# Settings
# ==============================
OUTLOOK_FOLDER = "Inbox"
SENDER_EMAIL = "dssvas@xyzncom"
DOWNLOAD_PATH = r"D:\Downloads\amar-offer"
DAYS_BACK = 10

FILE_PREFIX = "amar_offer_kpi_data_SAM"   # Custom prefix

# Ensure download folder exists
if not os.path.exists(DOWNLOAD_PATH):
    os.makedirs(DOWNLOAD_PATH)

# ==============================
# Connect to Outlook
# ==============================
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
inbox = outlook.GetDefaultFolder(6)   # 6 = Inbox

# Filter emails received in last N days
date_since = (datetime.now() - timedelta(days=DAYS_BACK)).strftime("%m/%d/%Y %H:%M %p")
messages = inbox.Items.Restrict(f"[ReceivedTime] >= '{date_since}'")
messages.Sort("[ReceivedTime]", True)

count = 0
for msg in messages:
    try:
        if msg.SenderEmailAddress.lower() == SENDER_EMAIL.lower():
            received_date = msg.ReceivedTime.strftime("%d-%b-%Y")  # e.g., 25-Aug-2025
            for idx, att in enumerate(msg.Attachments, start=1):
                # Keep original extension
                ext = os.path.splitext(att.FileName)[1]
                # Build custom filename
                new_filename = f"{FILE_PREFIX}_{received_date}{ext}"
                file_path = os.path.join(DOWNLOAD_PATH, new_filename)

                # Handle duplicate files (add counter)
                counter = 1
                while os.path.exists(file_path):
                    new_filename = f"{FILE_PREFIX}_{received_date}_{counter}{ext}"
                    file_path = os.path.join(DOWNLOAD_PATH, new_filename)
                    counter += 1

                att.SaveAsFile(file_path)
                print(f"✅ Downloaded: {file_path}")
            count += 1
    except Exception as e:
        print(f"⚠️ Error processing email: {e}")

print(f"\nFinished. Processed {count} emails from {SENDER_EMAIL}.")