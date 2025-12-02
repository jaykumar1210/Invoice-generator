# Company Configuration for Invoice Generator
# Edit these values to customize your invoices

# --- Basic company info shown on the invoice header ---
COMPANY_NAME = "Canadian Urban Transit Association"
COMPANY_ADDRESS = "55 york street, suite 1400"
COMPANY_CITY = "Toronto, ON M5J 1R7"
COMPANY_PHONE = "(416) 365-9800"
COMPANY_EMAIL = "membership@cutaactu.ca"
COMPANY_WEBSITE = "www.cutaactu.ca"

# --- Logo path (optional) ---
# Place your logo file in the same folder and update the filename.
# Set to None if you do not want a logo.
LOGO_PATH = "CUTA_logo.png"  # e.g. "company_logo.png"

# --- Fee increase settings for 2026 ---
FEE_INCREASE_PERCENT = 3.0   # e.g. 3.0 means 3% increase over 2025

# --- Invoice numbering and dates ---
INVOICE_PREFIX = "INV-2026-"              # used to build invoice number
PAYMENT_DUE_DATE = "December 31, 2026"    # text shown on invoices
MEMBERSHIP_PERIOD = "2026"                # text shown as membership period

# --- Payment instructions block (HTML-like, used in the PDF) ---
# You can customize the text but keep {company_name} and {due_date} placeholders;
# they will be filled automatically.
PAYMENT_INSTRUCTIONS = """
<b>Payment Methods:</b><br/>
• Wire Transfer: [Add your bank details here]<br/>
• Cheque: Payable to {company_name}<br/>
• Credit Card: Contact our billing department<br/>
<br/>
<b>Note:</b> This invoice reflects a {increase}% increase from 2025 rates.<br/>
Please remit payment by {due_date} to avoid service interruption.
"""
