import streamlit as st       # Creates the website interface (buttons, upload boxes)
import pandas as pd          # Organizes our extracted data into a neat table
import pdfplumber            # The tool that reads the invisible text inside PDF files
import re                    # The "Search Engine" that looks for specific word/number patterns
import io                    # Helps us create and hold the Excel file in the computer's memory

# ==========================================
# 1. SETUP
# ==========================================
# This name will always be forced into the first column of the Excel sheet
COMPANY_NAME = "AIT Internet Services Pvt Ltd"

# ==========================================
# 2. THE EXTRACTION ROBOT
# ==========================================
def extract_invoice_data(text):
    """
    This robot reads the messy PDF text. If it can't find a detail the normal way, 
    it uses aggressive backup plans (fallbacks) so NO box is left empty.
    """
    # Clean the text: Remove weird invisible formatting and quotes that confuse our search
    clean_text = text.replace('"', '').replace('\r', '')

    # Set up our empty boxes. We start with "Not Found", but our goal is to overwrite all of these.
    data = {
        "Billing Company Name": COMPANY_NAME,
        "GST Number": "Not Found",
        "Account Number Relationship No / Circuit ID / User Name": "Not Found",
        "Billing Period": "Not Found",
        "Billing Amount by Circuit ID": "Not Found",
        "Payment Due Date": "Not Found"
    }
    
    # ---------------------------------------------------------
    # STEP 1: FIND THE GST NUMBER (OR PAN NUMBER)
    # ---------------------------------------------------------
    # Find EVERY 15-character ID that looks like a standard Indian GST number
    all_gsts = re.findall(r'\b([0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[A-Z0-9]{3})\b', clean_text, re.IGNORECASE)
    
    # Filter the list: Does the GST contain AIT's specific company codes (AAMCA or AAACC)?
    ait_gst_pattern = re.compile(r'([0-9]{2}(?:AAMCA|AAACC)[A-Z0-9]{8})', re.IGNORECASE)
    ait_matches = [g for g in all_gsts if ait_gst_pattern.match(g)]
    
    if ait_matches:
        # Success! We found AIT's GST. Let's use it.
        data["GST Number"] = ait_matches[0].upper()
    elif all_gsts:
        # We didn't find AIT's, so just use the internet provider's GST.
        data["GST Number"] = all_gsts[0].upper()
    else:
        # EXTREME FALLBACK: If the bill has NO GST number at all, look for a 10-character PAN number
        all_pans = re.findall(r'\b([A-Z]{5}[0-9]{4}[A-Z]{1})\b', clean_text, re.IGNORECASE)
        if all_pans:
            data["GST Number"] = f"PAN: {all_pans[0].upper()}"
        else:
            data["GST Number"] = "GST/PAN Missing"

    # ---------------------------------------------------------
    # STEP 2: FIND THE ACCOUNT NUMBER
    # ---------------------------------------------------------
    # Different internet companies call the account ID different things. We check for all of them.
    acc_patterns = [
        r'(?:Relationship\s+No|ACCOUNT\s+NOS?\.?)[^\d]*(\d{8,15})',       # Airtel & Hathway main labels
        r'(?:Wi-Fi\s+ID|Fixedline\s+number)[^\d]*(\d{8,15}(?:_wifi|_dsl)?)', # Airtel specific Wi-Fi labels
        r'WiFi-?:\s*([0-9A-Za-z_]+)'                                         # Generic Wi-Fi labels
    ]
    
    acc_found = False
    for pattern in acc_patterns:
        match = re.search(pattern, clean_text, re.IGNORECASE)
        if match:
            # We add a single quote (') before the number so Excel doesn't delete leading zeros!
            data["Account Number Relationship No / Circuit ID / User Name"] = f"'{match.group(1).strip()}"
            acc_found = True
            break # Stop searching once we find it
            
    # EXTREME FALLBACK: If we couldn't find the labels above, just scan the top of the document 
    # for ANY number that starts with known ISP codes (like 133... or 200...)
    if not acc_found:
        top_text = clean_text[:2000] # Only look at the top part of the bill
        fallback_acc = re.search(r'\b(133[0-9]{7}|200[0-9]{8})\b', top_text)
        if fallback_acc:
            data["Account Number Relationship No / Circuit ID / User Name"] = f"'{fallback_acc.group(1)}"

    # ---------------------------------------------------------
    # STEP 3: FIND THE BILLING DATES
    # ---------------------------------------------------------
    # Look for a date range like "26 Feb 2025 to 25 Mar 2025"
    period_match = re.search(r'(\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{2,4})\s*(?:to|-)\s*(\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{2,4})', clean_text, re.IGNORECASE)
    
    if period_match:
        # Format it nicely with a hyphen
        data["Billing Period"] = f"{period_match.group(1).upper()} - {period_match.group(2).upper()}"
    else:
        # EXTREME FALLBACK: If "to" or "-" is missing, just find the first two dates printed near each other
        dates = re.findall(r'(\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{2,4})', clean_text, re.IGNORECASE)
        if len(dates) >= 2:
            data["Billing Period"] = f"{dates[0].upper()} - {dates[1].upper()}"

    # ---------------------------------------------------------
    # STEP 4: FIND THE BILLING AMOUNT
    # ---------------------------------------------------------
    # We check for the total in a strict order so we NEVER accidentally grab a "Late Fee" amount.
    
    # 1. Hathway's rounded off total (No decimals)
    hathway_round = re.search(r'Current\s*Total\s*\(Round\s*off\)[^\d]*([\d,]+)', clean_text, re.IGNORECASE)
    # 2. Airtel's safest total label
    airtel_exact = re.search(r'Total\s*\(Incl\.\s*Taxes\)[^\d]*([\d,]+\.\d{2})', clean_text, re.IGNORECASE)
    # 3. Hathway's standard decimal total
    hathway_exact = re.search(r'Current\s*Total(?!\s*\(Round)[^\d]*([\d,]+\.\d{2})', clean_text, re.IGNORECASE)
    # 4. Generic "Payable" label
    airtel_payable = re.search(r'Total\s*Amount\s*Payable[^\d]*([\d,]+\.\d{2})', clean_text, re.IGNORECASE)
    # 5. Last Resort label
    generic_total = re.search(r'Total\s*Amount[^\d]*([\d,]+\.\d{2})', clean_text, re.IGNORECASE)

    raw_amount = None

    # Pick the best match based on our priority list above
    if hathway_round:
        raw_amount = hathway_round.group(1).strip()
    elif airtel_exact:
        raw_amount = airtel_exact.group(1).strip()
    elif hathway_exact:
        raw_amount = hathway_exact.group(1).strip()
    elif airtel_payable:
        raw_amount = airtel_payable.group(1).strip()
    elif generic_total:
        raw_amount = generic_total.group(1).strip()
    else:
        # EXTREME FALLBACK: Look at the very bottom of the document for the word "Total" sitting next to ANY price tag.
        emergency_total = re.search(r'Total[^\d]*([\d,]{3,5}\.\d{2})', clean_text[-2000:], re.IGNORECASE)
        if emergency_total:
            raw_amount = emergency_total.group(1).strip()

    # SMART EXCEL FORMATTER: Make the numbers look exactly like the target screenshot
    if raw_amount:
        if raw_amount.endswith('.00'):
            # Convert '1,770.00' to just '1770' (Whole number, no quote needed)
            clean_val = raw_amount.replace('.00', '').replace(',', '')
            data["Billing Amount by Circuit ID"] = clean_val
        elif '.' in raw_amount or ',' in raw_amount:
            # Keeps decimals like '3,056.20' safe by adding a quote so Excel treats it as text
            data["Billing Amount by Circuit ID"] = f"'{raw_amount}"
        else:
            data["Billing Amount by Circuit ID"] = raw_amount
    else:
        # If the page is literally blank, output 0.00
        data["Billing Amount by Circuit ID"] = "0.00"

    # ---------------------------------------------------------
    # STEP 5: FIND THE DUE DATE
    # ---------------------------------------------------------
    # First, look for the actual Due Date
    due_match = re.search(r'(?:Due\s*date|PAYMENT\s*DUE\s*DATE)[^\d]*(\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{2,4})', clean_text, re.IGNORECASE)
    # Second, look for the Invoice Date
    inv_match = re.search(r'INVOICE\s*DATE[^\d]*(\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{2,4})', clean_text, re.IGNORECASE)
    
    if due_match:
        data["Payment Due Date"] = due_match.group(1).strip()
    elif inv_match:
        # Add "Inv Date:" prefix so you know it was a fallback
        data["Payment Due Date"] = f"Inv Date: {inv_match.group(1).strip()}"
    else:
        # EXTREME FALLBACK: If Due Date and Invoice Date are missing, grab the Bill Date
        bill_date = re.search(r'Bill\s*Date[^\d]*(\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{2,4})', clean_text, re.IGNORECASE)
        if bill_date:
            data["Payment Due Date"] = f"Bill Date: {bill_date.group(1).strip()}"

    # Hand back the neatly packed data
    return data

# ==========================================
# 3. THE WEBSITE (STREAMLIT UI)
# ==========================================
# Set up the webpage title and width
st.set_page_config(page_title="Telecom Parser", layout="wide")
st.title("📄 Enterprise Telecom Invoice Parser")

# Create the drag-and-drop file upload box
files = st.file_uploader("Upload Telecom Invoices (PDF)", type="pdf", accept_multiple_files=True)

# What happens when the user clicks the "Generate" button:
if files and st.button("Generate Excel Matrix"):
    records = [] # We will save all the extracted rows in this list
    
    # Show a loading spinner while the computer reads the PDFs
    with st.spinner("Extracting data and running aggressive fallbacks..."):
        for f in files:
            # Open the PDF file
            with pdfplumber.open(f) as doc:
                # Merge every single page of the PDF into one giant block of text 
                # (This ensures we don't miss data hidden in footers on page 4!)
                full_text = "\n".join([p.extract_text() for p in doc.pages if p.extract_text()])
                
                # Send the text to our robot and save the results
                records.append(extract_invoice_data(full_text))
                
    # Convert our list of data into a nice visual table
    df = pd.DataFrame(records)
    
    # Show a preview of the table on the website
    st.subheader("Data Preview")
    st.dataframe(df, use_container_width=True)
    
    # Get ready to build the Excel file in the computer's memory
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='xlsxwriter') as wr:
        df.to_excel(wr, index=False)
        ws = wr.sheets['Sheet1']
        
        # Make the Excel columns automatically wide enough to read the data
        for i, col in enumerate(df.columns):
            w = max(df[col].astype(str).map(len).max(), len(col)) + 4
            ws.set_column(i, i, w)
            
    # Show the download button so the user can grab their final Excel file
    st.download_button("📥 Download Excel Sheet", out.getvalue(), "AIT_Telecom_Invoices.xlsx", "application/vnd.ms-excel")