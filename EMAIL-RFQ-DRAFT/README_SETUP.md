 RFQ Email Automation System

A Python-based automation solution that streamlines Request for Quotation (RFQ) distribution by integrating Microsoft Outlook Desktop with Google Sheets.

The application retrieves RFQ records from Google Sheets, identifies manufacturers and their associated suppliers, dynamically generates customized RFQ emails using HTML templates, and distributes quotation requests through Outlook.

It also tracks email processing statuses, identifies failed deliveries, and provides automated error handling for Outlook connectivity and email creation.

 Features

- **Outlook Desktop Integration:** Connects to an existing Outlook instance or launches Outlook automatically.
- **Robust COM Initialization:** Handles Outlook COM initialization, connection retries, and connection errors.
- **Google Sheets Integration:** Retrieves RFQ records and supplier information directly from Google Sheets.
- **Manufacturer Mapping:** Identifies manufacturers, CAGE codes, part numbers, and associated supplier groups.
- **Supplier Email Extraction:** Extracts valid email addresses from supplier information using regular expressions.
- **Dynamic RFQ Generation:** Generates customized HTML-based RFQ emails using solicitation details and manufacturer information.
- **Automated Email Distribution:** Sends individual RFQ emails to associated suppliers through Outlook Desktop.
- **Custom Email Templates:** Generates structured quotation requests containing item descriptions, NSN numbers, quantities, delivery requirements, and quotation instructions.
- **Dynamic Subject Generation:** Creates supplier-specific email subjects using solicitation numbers, closing dates, and supplier identifiers.
- **Recipient Validation:** Normalizes email addresses and resolves recipients to improve compatibility with Outlook.
- **Status Tracking:** Updates Google Sheets with RFQ processing statuses.
- **Failure Tracking:** Records supplier email addresses associated with failed email creation.
- **Error Handling:** Implements retry mechanisms for Outlook connections and email creation.

 Tech Stack

| Technology | Purpose |
|---|---|
| Python | Core application |
| Microsoft Outlook | Automated email distribution |
| Outlook COM (pywin32) | Outlook application integration |
| Google Sheets API | RFQ data retrieval and status updates |
| gspread | Google Sheets integration |
| OAuth2 | Google service account authentication |
| Regular Expressions | Supplier email extraction |
| HTML | Dynamic RFQ email templates |
| Python COM | COM initialization and management |

 Workflow

1. Establish a connection with Microsoft Outlook Desktop.
2. Initialize the Outlook COM interface.
3. Authenticate with Google Sheets using service account credentials.
4. Retrieve RFQ records from the configured worksheet.
5. Identify records that have not already been marked as processed.
6. Extract solicitation details and quotation requirements.
7. Identify manufacturers and their associated supplier email addresses.
8. Generate customized RFQ email subjects and HTML bodies.
9. Send individual emails to the identified suppliers.
10. Update Google Sheets with processing statuses and failed email information.
11. Generate an execution summary containing total emails sent and errors encountered.

 Google Sheets Structure

The automation expects a worksheet containing RFQ information and manufacturer-specific supplier mappings.

RFQ Information

| Column | Description |
|---|---|
| STATUS | RFQ processing status |
| SOLICITATION # | Solicitation identification number |
| CLOSE DATE | Solicitation closing date |
| NSN# | National Stock Number |
| DESCRIPTION | Item description |
| QUANTITY | Required quantity |
| UNIT OF MEASUREMENT | Unit of measurement |
| REQUIRED DAYS | Expected delivery days |
| DELIVER TO | Delivery destination |
| SPECIAL INSTRUCTIONS | Additional requirements |

 Manufacturer & Supplier Information

The application supports up to 6 manufacturer groups, with up to 10 supplier email entries per manufacturer.

| Column Pattern | Description |
|---|---|
| MANUFACTURER_1 to MANUFACTURER_6 | Manufacturer names |
| CAGE-CODE_1 to CAGE-CODE_6 | Manufacturer CAGE codes |
| PART-NO_1 to PART-NO_6 | Manufacturer part numbers |
| S1-1 to S6-10 | Manufacturer-specific supplier email entries |

 Dynamic RFQ Email Generation

The application generates customized HTML email bodies containing:

- Solicitation number and closing date.
- National Stock Number (NSN).
- Item description.
- Manufacturer name and part number.
- Required quantity and unit of measurement.
- Expected delivery days.
- Delivery address.
- Special instructions.
- End-user information.
- Structured vendor quotation response template.
- Company email signature.

Each supplier receives an individually generated RFQ email with manufacturer-specific information.

 Status Tracking

The application tracks RFQ processing using Google Sheets.

| Status | Meaning |
|---|---|
| RFQ SENT | All supplier emails for the row were processed successfully |
| PARTIAL | Some emails were processed successfully while others failed |

Rows already marked as RFQ SENT are skipped during subsequent executions.

Failed supplier email addresses are recorded for further review.

 Installation & Setup

 1. Clone the Repository

```bash
git clone https://github.com/YOUR_USERNAME/rfq-email-automation.git

cd rfq-email-automation
```

 2. Create a Virtual Environment

```bash
python -m venv venv
```

Activate the environment:

**Windows:**

```bash
venv\Scripts\activate
```

 3. Install Dependencies

```bash
pip install pywin32 gspread oauth2client psutil
```

Note: `psutil` is optional because the application includes a Windows task-list fallback.

 4. Configure Google Sheets

Create a Google Cloud project and:

1. Enable Google Sheets API.
2. Enable Google Drive API.
3. Create a Google service account.
4. Download the service account JSON credentials.
5. Share the target Google Spreadsheet with the service account email.

 5. Configure Application Settings

Update the Google Sheets configuration in the Python script:

```python
GOOGLE_SHEETS_CONFIG = {
    'credentials_file': 'credentials.json',
    'spreadsheet_name': 'RFQ_SEND_SHEET',
    'worksheet_name': 'RFQ'
}
```

Replace the configuration values with your actual settings.

 Usage

Run the application:

```bash
python "RFQ AUTOMATION.py"
```

Before execution:

- Ensure Microsoft Outlook Desktop is installed and configured.
- Ensure Outlook is accessible through COM automation.
- Verify Google Sheets API credentials.
- Verify the RFQ worksheet structure.
- Confirm supplier email addresses are valid.

The application requests confirmation before starting the automation.

**Important:** This application sends emails directly through Outlook. It does not simply save drafts.

 Security

- Never upload Google service account credentials.
- Never commit passwords, API keys, or sensitive configuration files.
- Review embedded email signatures and organizational information before publishing.
- Use `.gitignore` to exclude credentials and other sensitive files.

 Requirements

- Windows operating system.
- Python 3.9+.
- Microsoft Outlook Desktop with COM automation support.
- Google Cloud service account.
- Google Sheets API and Google Drive API access.
- Configured RFQ Google Spreadsheet.

 Author

Developed using Python, Outlook COM automation, and Google Sheets API to streamline supplier RFQ distribution and communication workflows.
