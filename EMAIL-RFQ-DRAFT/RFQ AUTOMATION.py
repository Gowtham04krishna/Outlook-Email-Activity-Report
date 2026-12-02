"""
RFQ Email Automation using Outlook Desktop Application
Fixed version with proper COM initialization and error handling
"""

import win32com.client as win32
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import re
import time
import pythoncom
import subprocess
import sys
import os 

# ============================================================================
# CONFIGURATION
# ============================================================================

GOOGLE_SHEETS_CONFIG = {
    'credentials_file': r"C:\Automations\credentials.json",
    'spreadsheet_name': 'RFQ_SEND_SHEET',
    'worksheet_name': 'RFQ'
}

# Email Signature HTML
EMAIL_SIGNATURE = """
<p class=MsoNormal>&nbsp;</p>
<p class=MsoNormal>&nbsp;</p>

<table border=0 cellspacing=0 cellpadding=0 style='border-collapse:collapse'>
 <tr>
  <td rowspan=2 valign=top style='padding:0cm 5.4pt 0cm 0cm'>
   <img src="data:image/png;base64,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" alt="Prudent Tech LLC" width="148" height="144">
  </td>
  <td valign=bottom style='padding:0cm 0cm 0cm 5.4pt'>
   <p style='margin:0cm'><b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>With Best Regards</span></b></p>
   <p style='margin:0cm'><b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>Saji Chacko - Manager, Operations</span></b></p>
   <p style='margin:0cm'><b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>Prudent Tech LLC</span></b></p>
   <p style='margin:0cm'><b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>SBA-Certified WOSB & EDWOSB</span></b></p>
   <p style='margin:0cm'><b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>UEI: L14NUMM5NL85 | CAGE:99EL2</span></b></p>
   <p style='margin:0cm'><b><span style='font-size:12.0pt;font-family:Arial,sans-serif;color:black'>Office</span></b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>: 484 672 9160</span></p>
   <p style='margin:0cm'><b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>Email</span></b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>: </span><a href="mailto:rfq2@prudent-techco.com"><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:#1155CC'>rfq2@prudent-techco.com</span></a></p>
   <p style='margin:0cm'><b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>Website</span></b><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>: </span><a href="https://prudent-techco.com"<span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:#1155CC'>https://prudent-techco.com</span></a></p>
   <p style='margin:0cm'><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'><b>Address:</b> 505 Carr Road, Suite 200</span></p>
   <p style='margin:0cm'><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>Wilmington, Delaware - 19809</span></p>
   <p style='margin:0cm'><span style='font-size:12.0pt;font-family:"Times New Roman",serif;color:black'>United States</span></p>
  </td>
 </tr>
</table>

<p class=MsoNormal>&nbsp;</p>
"""

# ============================================================================
# OUTLOOK CONNECTION FUNCTIONS
# ============================================================================

def is_outlook_running():
    """Check if Outlook is running"""
    try:
        import psutil
        return any('OUTLOOK.EXE' in p.name().upper() for p in psutil.process_iter(['name']))
    except:
        # If psutil not available, try a different method
        import os
        tasklist = os.popen('tasklist').read()
        return 'OUTLOOK.EXE' in tasklist.upper()


def start_outlook():
    """Start Outlook if not running"""
    if not is_outlook_running():
        print("   📧 Starting Outlook application...")
        try:
            subprocess.Popen(['outlook.exe'])
            print("   ⏳ Waiting 15 seconds for Outlook to start...")
            time.sleep(15)
            print("   ✅ Outlook started")
        except Exception as e:
            print(f"   ⚠️  Could not start Outlook automatically: {e}")
            print("   Please start Outlook manually and press Enter...")
            input()
    else:
        print("   ✅ Outlook is already running")


def connect_to_outlook_robust():
    """
    Connect to Outlook with proper COM initialization and retry logic
    """
    max_retries = 3
    retry_delay = 3
    
    # Initialize COM
    try:
        pythoncom.CoInitialize()
        print("   ✅ COM library initialized")
    except:
        pass  # May already be initialized
    
    # Ensure Outlook is running
    start_outlook()
    
    # Try to connect with retries
    for attempt in range(max_retries):
        try:
            print(f"   🔄 Connection attempt {attempt + 1}/{max_retries}...")
            
            # Small delay before each attempt
            if attempt > 0:
                time.sleep(retry_delay)
            
            # Try to get existing Outlook instance first
            try:
                outlook = win32.GetActiveObject('Outlook.Application')
                print("   ✅ Connected to existing Outlook instance")
            except:
                # Create new instance if none exists
                outlook = win32.Dispatch('Outlook.Application')
                print("   ✅ Created new Outlook instance")
            
            # Test the connection by accessing namespace
            namespace = outlook.GetNamespace("MAPI")
            
            # Try to access folders to verify connection works
            try:
                drafts = namespace.GetDefaultFolder(16)  # 16 = olFolderDrafts
                print(f"   ✅ Successfully accessed Drafts folder")
            except Exception as e:
                print(f"   ⚠️  Warning accessing Drafts: {e}")
            
            return outlook, namespace
            
        except Exception as e:
            print(f"   ❌ Attempt {attempt + 1} failed: {str(e)}")
            if attempt < max_retries - 1:
                print(f"   ⏳ Retrying in {retry_delay} seconds...")
            else:
                print("\n" + "=" * 70)
                print("❌ FAILED TO CONNECT TO OUTLOOK")
                print("=" * 70)
                print("\n🔧 Troubleshooting Steps:")
                print("1. Close this script completely")
                print("2. Open Outlook Desktop manually")
                print("3. Wait until Outlook is fully loaded (check system tray)")
                print("4. Run this script again")
                print("\n💡 Additional checks:")
                print("   • Run as Administrator")
                print("   • Check Windows RPC service: 'sc query RpcSs' in cmd")
                print("   • Temporarily disable antivirus")
                print("   • Ensure Outlook is not in Safe Mode")
                raise
    
    return None, None


# =====================================================================================================
# HELPER FUNCTIONS
# =====================================================================================================

# ============================================================================
# FIX FOR OUTLOOK PWA INVALID RECIPIENT ISSUE
# ============================================================================

def normalize_email_address(email):
    """
    Normalize and clean email addresses so Outlook PWA accepts them.
    Removes display names and ensures SMTP format.
    """
    if not email:
        return ""
    email = str(email).strip().replace(";", ",")
    # Extract only the email part if display name exists
    if "<" in email and ">" in email:
        email = email[email.find("<") + 1:email.find(">")].strip()
    return email


def fix_recipients_pwa(mail):
    """
    Reformat recipient fields (To, CC, BCC) so drafts can be sent from both
    Outlook Classic and Outlook PWA without 'invalid recipient' errors.
    """
    try:
        if mail.To:
            mail.To = "; ".join([
                normalize_email_address(e)
                for e in str(mail.To).split(",")
                if e.strip()
            ])
        if hasattr(mail, "Recipients"):
            try:
                mail.Recipients.ResolveAll()
            except Exception as e:
                print(f"   ⚠️ Warning: Could not resolve recipients ({e})")
    except Exception as e:
        print(f"   ⚠️ Error fixing recipients: {e}")

def extract_email_from_text(text):
    """Extract email address from text using regex"""
    if not text or text.strip() == '':
        return None
    
    email_pattern = r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}'
    matches = re.findall(email_pattern, str(text))
    
    return matches[0] if matches else None


def get_manufacturer_groups(row):
    """
    Extract manufacturer groups from the sheet structure.
    Returns list of dictionaries with manufacturer info and suppliers
    """
    manufacturers = []
    
    for mfr_num in range(1, 7):
        mfr_col = f'MANUFACTURER_{mfr_num}'
        cage_col = f'CAGE-CODE_{mfr_num}'
        part_col = f'PART-NO_{mfr_num}'
        
        mfr_name = str(row.get(mfr_col, '')).strip()
        cage_code = str(row.get(cage_col, '')).strip()
        part_no = str(row.get(part_col, '')).strip()
        
        if not mfr_name or not cage_code or not part_no:
            continue
        
        suppliers = []
        for supplier_num in range(1, 11):
            supplier_col = f'S{mfr_num}-{supplier_num}'
            
            if supplier_col in row:
                email_text = str(row.get(supplier_col, '')).strip()
                email = extract_email_from_text(email_text)
                
                if email:
                    suppliers.append({
                        'column': supplier_col,
                        'email': email
                    })
        
        if suppliers:
            manufacturers.append({
                'number': mfr_num,
                'name': mfr_name,
                'cage_code': cage_code,
                'part_no': part_no,
                'suppliers': suppliers
            })
    
    return manufacturers


def create_rfq_email_body_html(row_data, manufacturer_name, manufacturer_pn, subject_line):
    """
    Create RFQ email body in EXACT Outlook Classic HTML format
    This matches what Outlook generates when you create a table manually
    """
    
    # Escape any HTML characters in data
    def escape_html(text):
        if text is None:
            return ''
        return str(text).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    
    # Format the delivery address with proper line breaks
    delivery_address = "505 Carr Road, Suite 200,<br>Wilmington, Delaware - 19809 <br>US"
    
    html_body = f"""<html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns:m="http://schemas.microsoft.com/office/2004/12/omml" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta http-equiv=Content-Type content="text/html; charset=us-ascii">
<meta name=Generator content="Microsoft Word 15 (filtered medium)">
<style>
<!--
/* Font Definitions */
@font-face
	{{font-family:"Cambria Math";
	panose-1:2 4 5 3 5 4 6 3 2 4;}}
@font-face
	{{font-family:Calibri;
	panose-1:2 15 5 2 2 2 4 3 2 4;}}
/* Style Definitions */
p.MsoNormal, li.MsoNormal, div.MsoNormal
	{{margin:0in;
	font-size:12.0pt;
	font-family:"Calibri",sans-serif;}}
span.EmailStyle17
	{{mso-style-type:personal-compose;
	font-family:"Calibri",sans-serif;
	color:windowtext;}}
.MsoChpDefault
	{{mso-style-type:export-only;
	font-family:"Calibri",sans-serif;}}
@page WordSection1
	{{size:8.5in 11.0in;
	margin:1.0in 1.0in 1.0in 1.0in;}}
div.WordSection1
	{{page:WordSection1;}}
-->
</style>
</head>
<body lang=EN-US link="#0563C1" vlink="#954F72" style='word-wrap:break-word'>
<div class=WordSection1>

<p class=MsoNormal><b>Greetings from Prudent Tech LLC !!</b></p>

<p class=MsoNormal>&nbsp;</p>

<p class=MsoNormal><span style="font-size:14pt;"><b>Note :</b> “ The End user of this Quote is the US  Govt. This is a High Probability Order. Looking for competitive pricing for immediate submission ”.</span></p>

<p class=MsoNormal>&nbsp;</p>

<p class=MsoNormal>Appreciate receiving your best &amp; lowest quote along with Lead Time, Taxes, Freight / Shipping cost for our requirement detailed below:</p>

<p class=MsoNormal>&nbsp;</p>

<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0 width="60%" style='width:60.0%;border-collapse:collapse;border:none'>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>S. No</b></p>
  </td>
  <td width="92%" colspan=2 valign=top style='width:92.0%;border:solid windowtext 1.0pt;border-left:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>Particulars</b></p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>1</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>NSN#</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>{escape_html(row_data.get('NSN#', 'N/A'))}</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>2</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>ITEM DESCRIPTION</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>{escape_html(row_data.get('DESCRIPTION', ''))}</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>3</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>MANUFACTURER NAME &amp; P/N</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>{escape_html(manufacturer_name)}<br>P/N : {escape_html(manufacturer_pn)}</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>4</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>QUANTITY &amp; UOM</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>{escape_html(row_data.get('QUANTITY', ''))} {escape_html(row_data.get('UOM', 'EA'))}</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>5</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>EXPECTED DELIVERY DAYS</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>{escape_html(row_data.get('REQUIRED DAYS', 'N/A'))}</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>6</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>DELIVER TO</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>{delivery_address}</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>7</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>SPECIAL INSTRUCTIONS</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>{escape_html(row_data.get('SPECIAL INSTRUCTIONS', 'None'))}</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>8</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>END USER</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>DOD</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>9</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>END USER LOCATION</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>INSIDE USA</p>
  </td>
 </tr>

</table>

<p class=MsoNormal>&nbsp;</p>

<p class=MsoNormal>&nbsp;</p>

<p class=MsoNormal><b><u>RFQ Template (To be filled in by the vendor)</u></b></p>

<p class=MsoNormal>&nbsp;</p>

<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0 width="60%" style='width:60.0%;border-collapse:collapse;border:none'>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>S. No</b></p>
  </td>
  <td width="92%" colspan=2 valign=top style='width:92.0%;border:solid windowtext 1.0pt;border-left:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>Particulars</b></p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>1</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Manufacturer's Name</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>2</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Manufacturer's Part #</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>3</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Are you quoting for an Alternate / Equivalent Product?<br>If Yes --</b></p>
  <p class=MsoNormal>&nbsp;</p>
  <p class=MsoNormal><b>Manufacturer Name:</b></p>
  <p class=MsoNormal>&nbsp;</p>
  <p class=MsoNormal><b>Part No.</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>4</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Unit Price</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>5</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Quantity offered</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>6</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Discount offered</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>7</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Handling / Freight / Shipping charges</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>8</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Tax</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>9</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Any other charges</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>10</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Payment terms</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>11</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Lead time</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>12</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Approximate weight</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
 <tr>
  <td width="8%" valign=top style='width:8.0%;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal align=center style='text-align:center'><b>13</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal><b>Any other information that you wish to share</b></p>
  </td>
  <td width="46%" valign=top style='width:46.0%;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0in 5.4pt 0in 5.4pt'>
  <p class=MsoNormal>&nbsp;</p>
  </td>
 </tr>
</table>

<p class=MsoNormal>&nbsp;</p>

<p class=MsoNormal><b>Kindly share the Spec Sheet, Certificate of origin and traceability certificate for the item you are quoting.</b></p>

<p class=MsoNormal>&nbsp;</p>

<p class=MsoNormal>Please ensure to mention our RFQ# in your Quote.</p>

{EMAIL_SIGNATURE}

</div>
</body>
</html>
"""
    
    return html_body

def sent_email_safe(outlook, email, subject, body_html, retry_count=3):
    """
    Safely create a draft email with retry logic (PWA-safe version)
    """
    for attempt in range(retry_count):
        try:
            # Small delay between email creation to avoid overwhelming Outlook
            if attempt > 0:
                time.sleep(3)

            mail = outlook.CreateItem(0)  # 0 = olMailItem

            # --- Fix recipient formatting for Outlook PWA ---
            mail.To = "; ".join([
                normalize_email_address(e)
                for e in str(email).split(",")
                if e.strip()
            ])
            fix_recipients_pwa(mail)

            mail.Subject = subject
            mail.HTMLBody = body_html

            return True, mail

        except Exception as e:
            if attempt < retry_count - 1:
                time.sleep(2)
                continue
            else:
                return False, None

def update_status(sheet, row_index, status_text):
    try:
        status_col_index = 1  # ⚠️ CHANGE if needed
        sheet.update_cell(row_index, status_col_index, status_text)
        print(f"📄 Row {row_index} → {status_text}")
    except Exception as e:
        print(f"⚠️ Status update failed: {e}")


def update_failed_log(sheet, row_index, failed_emails):
    try:
        failed_col_index = 1  # ⚠️ CHANGE if needed
        failed_text = ", ".join(failed_emails)
        sheet.update_cell(row_index, failed_col_index, failed_text)
        print(f"📝 Failed emails logged for row {row_index}")
    except Exception as e:
        print(f"⚠️ Failed log update error: {e}")

# ============================================================================
# MAIN AUTOMATION FUNCTION
# ============================================================================

def sent_emails_from_gsheet():
    """Main function to read Google Sheets and create draft emails"""
    
    print("=" * 70)
    print("Starting RFQ Email Automation (Outlook Desktop)")
    print("Fixed Version with Robust Error Handling")
    print("=" * 70)
    
    # Step 1: Initialize Outlook with robust connection
    print("\n📧 Connecting to Outlook Desktop...")
    
    try:
        outlook, namespace = connect_to_outlook_robust()
        
                   
    except Exception as e:
        print(f"\n❌ FATAL ERROR: Cannot continue without Outlook connection")
        print(f"Error details: {str(e)}")
        return
    
    # Step 2: Connect to Google Sheets
    print("\n📊 Connecting to Google Sheets...")
    
    try:
        scope = ['https://spreadsheets.google.com/feeds',
                 'https://www.googleapis.com/auth/drive']
        
        creds = ServiceAccountCredentials.from_json_keyfile_name(
            GOOGLE_SHEETS_CONFIG['credentials_file'], scope)
        client = gspread.authorize(creds)
        
        sheet = client.open(GOOGLE_SHEETS_CONFIG['spreadsheet_name']).worksheet(
            GOOGLE_SHEETS_CONFIG['worksheet_name'])
        
        raw_records = sheet.get_all_records()
        
        # Clean column names
        records = []
        for row in raw_records:
            cleaned_row = {}
            for key, value in row.items():
                clean_key = str(key).strip().replace('\n', ' ')
                clean_key = re.sub(r'\s+', ' ', clean_key)
                cleaned_row[clean_key] = value
            records.append(cleaned_row)
        
        print(f"✅ Connected! Found {len(records)} rows")
        
    except Exception as e:
        print(f"❌ Failed to connect to Google Sheets: {str(e)}")
        return
    
    # Step 3: Process rows and create drafts
    print("\n📝 Processing rows and creating drafts...")
    print("-" * 70)
    
    mails_sent = 0
    
    errors = []
    for row_index, row in enumerate(records, start=2):
        print(f"\n🔍 Processing Row {row_index}...")
        
        # Check RFQ status
        rfq_sent = str(row.get('STATUS', '')).strip().upper()
        if rfq_sent == "RFQ SENT":
            print("   ⏭️ Already processed")
            continue
        
        # Check solicitation number
        solicitation_num = str(row.get('SOLICITATION #', '')).strip()
        if not solicitation_num:
            print(f"   ⏭️  Skipped - No SOLICITATION #")
            continue
        
        print(f"   Solicitation #: {solicitation_num}")
        
        # Get row data
        row_data = {
            'SOLICITATION #': solicitation_num,
            'CLOSE DATE': str(row.get('CLOSE DATE', '')),
            'NSN#': str(row.get('NSN#', '')).strip(),
            'DESCRIPTION': str(row.get('DESCRIPTION', '')).strip(),
            'QUANTITY': str(row.get('QUANTITY', '')).strip(),
            'UOM': str(row.get('UNIT OF MEASUREMENT', 'EA')).strip(),
            'REQUIRED DAYS': str(row.get('REQUIRED DAYS', '')).strip(),
            'DELIVER TO': str(row.get('DELIVER TO', '')).strip(),
            'SPECIAL INSTRUCTIONS': str(row.get('SPECIAL INSTRUCTIONS', '')).strip(),
        }
        
        # Create subject components
        last_5_digits = solicitation_num[-5:] if len(solicitation_num) >= 5 else solicitation_num
        close_date = row_data['CLOSE DATE']
        if close_date:
            month, day, *_ = close_date.split('/')
            close_date_formatted = f"{int(month):02d}{int(day):02d}"
        else:
            close_date_formatted = 'NODATE'
        
        # Get manufacturers
        manufacturers = get_manufacturer_groups(row)
        
        print(f"   Found {len(manufacturers)} manufacturer(s) with suppliers")
        
        row_success = False 
        row_errors = []

        for mfr in manufacturers:
            mfr_name = mfr['name']
            mfr_part = mfr['part_no']
            mfr_num = mfr['number']

            print(f"   📦 Manufacturer {mfr_num}: {mfr_name}")

            for supplier in mfr['suppliers']:
                email = supplier['email']
                supplier_col = supplier['column']

                subject_line = f"URGENT RFQ {close_date_formatted}-{last_5_digits}-{supplier_col}"

                print(f"      sending mail to: {email}...", end=" ")

                body_html = create_rfq_email_body_html(
                    row_data, mfr_name, mfr_part, subject_line
                )

                success, mail = sent_email_safe(
                    outlook, email, subject_line, body_html
                )

                if success:
                    mail.Send()
                    time.sleep(3)
                    mails_sent += 1
                    row_success = True
                    print("✅")
                else:
                    row_errors.append(email)
                    print("❌ Failed to send")
     
        if row_errors:
            update_failed_log(sheet, row_index, row_errors)

        if row_success and not row_errors:
            update_status(sheet, row_index, "RFQ  SENT")
        elif row_success and row_errors:
            update_status(sheet, row_index, "PARTIAL")
        
        errors.extend(row_errors)
 
    # Summary
    print("-" * 70)
    print("\n" + "=" * 70)
    print("Process Complete!")
    print(f"✅ Total mails sent: {mails_sent}")
    print(f"❌ Total errors: {len(errors)}")
    print("=" * 70)
    
    if errors:
        print("\n⚠️  Errors encountered:")
        for error in errors[:5]:
            print(f"  - {error}")
        if len(errors) > 5:
            print(f"  ... and {len(errors) - 5} more errors")
    
    if mails_sent > 0:
        print("\n✅ SUCCESS! All mails are sent!")
    else:
        print("\n⚠️  No mails were sent. Check the log above for details.")


# ============================================================================
# RUN THE SCRIPT
# ============================================================================

if __name__ == "__main__":
    print("\n🚀 RFQ Email Automation - Fixed Version")
    print("=" * 70)
    print("\n⚠️  IMPORTANT: Before running, make sure:")
    print("  1. ✓ Close Outlook if it's open")
    print("  2. ✓ Close any other programs using COM")
    print("  3. ✓ credentials.json is in C:\\RFQ_AUTOMATION\\")
    print("  4. ✓ You have Administrator privileges")
    
    response = input("\nReady to start? (yes/no): ")
    
    if response.lower() in ['yes', 'y']:
        sent_emails_from_gsheet()
    else:
        print("Cancelled by user")
input("Press Enter to exit...")
