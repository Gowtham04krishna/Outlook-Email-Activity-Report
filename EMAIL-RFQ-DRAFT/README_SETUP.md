# Outlook Email Activity Report (standalone)

This app is separate from your existing RFQ draft automation. It does not create, edit, or send RFQ emails.

## What it does
- Provides a Windows desktop window with a calendar date picker and Search button.
- Scans folders recursively in all stores attached to the current Outlook profile, including accessible PST/archive stores.
- Counts received and sent email messages for the selected local Outlook date.
- Appends a row to a Google Sheets worksheet for each search.

## Important security note
A Google service-account private key was previously pasted into chat. Treat that key as compromised: revoke/delete that key in Google Cloud Console and create a replacement only if needed. Never paste the replacement key into chat or commit it to source control. Keep the JSON file on your own computer and restrict access to it.

## Requirements
- Windows
- Classic Outlook desktop installed and configured with the intended account and archives
- Python 3.10+ recommended
- Google Cloud project with Google Sheets API enabled
- Google service-account JSON key
- Destination Google spreadsheet

> The new Outlook for Windows may not expose the classic COM interface required by `pywin32`. Use classic Outlook desktop for this version.

## Setup

### 1. Create a folder
For example:
`C:\Automations\OutlookEmailActivity\`

Copy these files into it:
- `email_activity_report.py`
- `requirements.txt`

### 2. Install Python packages
Open Command Prompt and run:

```bat
cd C:\Automations\OutlookEmailActivity
py -m pip install -r requirements.txt
```

If `py` is not recognized, install Python from python.org and select the option to add Python to PATH.

### 3. Prepare Google Sheets access
1. In Google Cloud Console, select/create a project.
2. Enable **Google Sheets API** for the project.
3. Create a service account and create/download a JSON key.
4. Save the JSON key on your computer. Recommended filename:
   `C:\Automations\OutlookEmailActivity\google-service-account.json`
5. Do not put the JSON file in a public folder or share it.
6. Open the JSON locally in Notepad and copy the `client_email` value (not the private key).
7. Open the Google spreadsheet where you want the report.
8. Share that spreadsheet with the service-account `client_email` as an **Editor**.
9. Copy the spreadsheet ID from the URL:
   `https://docs.google.com/spreadsheets/d/SPREADSHEET_ID/edit`
10. The worksheet tab will be created automatically if it does not exist. Default tab name: `Email Activity`.

If you already have a valid service-account key that was not exposed, you can use it. Do not reuse a key that was pasted into chat; revoke it first.

### 4. Start the app

```bat
cd C:\Automations\OutlookEmailActivity
py email_activity_report.py
```

In the desktop window:
1. Select the date in the calendar.
2. Browse to the service-account JSON file.
3. Paste the Google spreadsheet ID.
4. Keep or change the worksheet name.
5. Click **Search**.
6. Wait for the scan to finish. A row is appended to Google Sheets.

### 5. Optional: avoid re-entering settings
Set these environment variables in Windows before launching the app:

```bat
set GOOGLE_SERVICE_ACCOUNT_JSON=C:\Automations\OutlookEmailActivity\google-service-account.json
set GOOGLE_SHEETS_SPREADSHEET_ID=YOUR_SPREADSHEET_ID
set GOOGLE_SHEETS_WORKSHEET=Email Activity
py email_activity_report.py
```

You can also make a shortcut or `.bat` launcher containing those commands. The app remembers no credentials in a separate config file by default.

## Google Sheets columns
- Search Date
- Mailbox
- Emails Received
- Emails Sent
- Folders Scanned
- Mail Items Examined
- Stores Scanned
- Store Names
- Outlook Profile SMTP
- Search Timestamp
- Status
- Notes

## Scope and counting notes
- The scan starts at the root folder of each store shown in Outlook's profile. This includes attached PST archives when Outlook exposes them as stores.
- It cannot scan archive files that are not attached/open in the Outlook profile, inaccessible folders, or mailboxes you do not have permission to read.
- Outlook COM date fields use the computer's local Outlook time zone.
- The code classifies a message as sent when its SentOn date matches and the sender matches the current Outlook profile's SMTP address, or the folder is clearly a Sent Items/Sent Mail folder. It classifies received messages using ReceivedTime, excluding messages identified as sent.
- If Outlook's profile SMTP address cannot be resolved, or messages are sent from aliases/shared mailboxes, classification may be imperfect. Review the profile address and any warnings shown in the app.
- The report counts mail items found in folders. Copies of the same message stored as separate items in multiple folders may be counted more than once.
- Drafts are not counted as sent mail just because they exist in Drafts. The app does not send, move, delete, or edit messages.
- First run may be slow if the Outlook profile has a large mailbox or many archive files.
- This version reports the mailbox label requested (`rfq2@prudent-techco.com`) while scanning all stores in the active Outlook profile. Make sure that profile and its stores are the intended ones.

## Troubleshooting
- **No Outlook interface / COM error:** use classic Outlook desktop, open it once, and confirm the target profile is configured.
- **Google API permission error:** confirm Sheets API is enabled and the spreadsheet is shared with the service-account email as Editor.
- **Spreadsheet not found:** verify the spreadsheet ID, not the full URL, is entered.
- **No archive mail counted:** in Outlook, use File > Account Settings / Data Files to confirm the archive PST is attached and visible in the folder pane, then restart the app.
- **Unexpected counts:** test one known date and inspect the app's warning notes. Alias/shared mailbox handling and duplicate copied messages can affect totals.
