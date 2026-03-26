#!/usr/bin/env python3
"""
PACL Certificate Status Checker
================================
Automates checking PACL certificate refund status from an Excel/.numbers file
against https://www.sebipaclrefund.co.in/Refund/Enquiry

Usage:
    python3 pacl_checker.py <input_file> [--output <output_file>]

Supported Formats:
    - .xlsx (Excel)
    - .numbers (Apple Numbers)

Input Format:
    - Column A: Certificate numbers (with header row "Certificate Number")
    - Column B: Status (filled by this script)
"""

import sys
import os
import time
import argparse
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ─── Configuration ────────────────────────────────────────────────────────────

BASE_URL = "https://www.sebipaclrefund.co.in"
ENQUIRY_URL = f"{BASE_URL}/Refund/Enquiry"
NEW_CAPTCHA_URL = f"{BASE_URL}/Refund/GetNewCaptcha"
CLAIM_DETAILS_URL = f"{BASE_URL}/Refund/GetInvestorClaimDetails"

MAX_RETRIES = 3
DELAY_BETWEEN_REQUESTS = 1.5  # seconds between each certificate check
RETRY_DELAY = 3  # seconds between retries on failure

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/javascript, */*; q=0.01",
    "Accept-Language": "en-US,en;q=0.9",
    "X-Requested-With": "XMLHttpRequest",
    "Referer": ENQUIRY_URL,
}


# ─── Core Functions ───────────────────────────────────────────────────────────

def create_session():
    """Create a new HTTP session and initialize cookies by visiting the page."""
    session = requests.Session()
    session.headers.update(HEADERS)

    # Visit the main page to get session cookies
    resp = session.get(ENQUIRY_URL, timeout=30)
    resp.raise_for_status()

    # Extract the initial CAPTCHA value from the hidden field
    soup = BeautifulSoup(resp.text, "html.parser")
    captcha_field = soup.find("input", {"id": "hGenCaptcha"})
    initial_captcha = captcha_field["value"] if captcha_field else None

    # Also extract the __RequestVerificationToken if present
    token_field = soup.find("input", {"name": "__RequestVerificationToken"})
    token = token_field["value"] if token_field else None

    return session, initial_captcha, token


def get_fresh_captcha(session):
    """Fetch a new CAPTCHA value from the server."""
    resp = session.get(NEW_CAPTCHA_URL, timeout=30)
    resp.raise_for_status()
    captcha_text = resp.text.strip().strip('"')
    return captcha_text


def check_certificate_status(session, certificate_number, token=None):
    """
    Check the status of a single certificate number.
    Returns a dict with 'status' (short summary) and 'details' (full info).
    """
    # Get a fresh CAPTCHA for each request
    captcha_value = get_fresh_captcha(session)

    # Build the POST payload
    payload = {
        "CertificateNumber": str(certificate_number).strip(),
        "txtCaptcha_Value": captcha_value,
        "hdf_CaptchaValue": captcha_value,
    }

    if token:
        payload["__RequestVerificationToken"] = token

    # Make the API call
    resp = session.post(
        CLAIM_DETAILS_URL,
        data=payload,
        timeout=30,
    )
    resp.raise_for_status()

    # The API returns HTML, parse it with BeautifulSoup
    return parse_html_response(resp.text)


def parse_html_response(html_text):
    """
    Parse the HTML response from GetInvestorClaimDetails.
    Returns a dict with structured fields for each Excel column.
    """
    soup = BeautifulSoup(html_text, "html.parser")

    # Get all text content for quick status detection
    all_text = soup.get_text(separator=" ", strip=True)

    # Check for error/invalid messages
    if "invalid" in all_text.lower():
        return {
            "investor_name": "",
            "claimed_amount": "",
            "eligible_refund": "",
            "claim_status": all_text.strip(),
            "paid_to_bank": "N/A",
            "is_error": True,
        }

    # Extract data from table cells
    table = soup.find("table", class_="ShowEnquiryDetailstbl")
    if not table:
        return {
            "investor_name": "",
            "claimed_amount": "",
            "eligible_refund": "",
            "claim_status": all_text.strip() or "No data returned",
            "paid_to_bank": "N/A",
            "is_error": True,
        }

    # Parse all TD elements into label:value pairs
    cells = table.find_all("td")
    cell_texts = []
    for cell in cells:
        text = cell.get_text(strip=True)
        if text and text != "\xa0":  # skip &nbsp;
            cell_texts.append(text)

    # Build a field map from label:value pairs
    fields = {}
    i = 0
    while i < len(cell_texts):
        text = cell_texts[i]
        # Check if this looks like a label (ends with ":")
        if text.endswith(":") and i + 1 < len(cell_texts) and not cell_texts[i + 1].endswith(":"):
            key = text.rstrip(":").strip()
            value = cell_texts[i + 1].strip()
            fields[key] = value
            i += 2
        else:
            # Standalone text (like the full claim status message)
            if "claim application status" in text.lower():
                fields["Claim application status"] = text
            elif not fields.get("status_detail"):
                fields["status_detail"] = text
            i += 1

    # Normalize field keys — the website uses curly apostrophes (') sometimes
    normalized = {}
    for k, v in fields.items():
        norm_key = k.replace("\u2019", "'").replace("\u2018", "'")
        normalized[norm_key] = v
    fields = normalized

    # Extract structured fields
    investor_name = fields.get("Investor's name as per PACL certificate", "")
    claimed_amount = fields.get("Total amount claimed by Investor", "")
    eligible_refund = fields.get("Eligible refund amount", "")

    # Determine claim status and whether paid to bank
    claim_status = fields.get("Claim application status", "")
    status_detail = fields.get("status_detail", "")

    # The detailed status message (e.g. "has been processed and paid into your bank account")
    if status_detail:
        claim_status = status_detail if not claim_status else claim_status

    # Determine paid_to_bank
    full_text = all_text.lower()
    if "paid into your bank account" in full_text or "paid in your bank" in full_text:
        paid_to_bank = "✅ YES - Paid to Bank"
    elif "processed" in full_text and "bank" in full_text:
        paid_to_bank = "✅ YES - Paid to Bank"
    elif "rejected" in full_text:
        paid_to_bank = "❌ Rejected"
    elif "pending" in full_text or "under process" in full_text:
        paid_to_bank = "⏳ Pending"
    elif investor_name:  # We got data but no clear bank payment info
        paid_to_bank = "Status unclear - check details"
    else:
        paid_to_bank = "N/A"

    return {
        "investor_name": investor_name,
        "claimed_amount": claimed_amount,
        "eligible_refund": eligible_refund,
        "claim_status": claim_status or status_detail or "Data retrieved",
        "paid_to_bank": paid_to_bank,
        "is_error": False,
    }


# ─── File Reading Functions ───────────────────────────────────────────────────

def convert_numbers_to_workbook(filepath):
    """Convert an Apple .numbers file to an openpyxl Workbook."""
    from numbers_parser import Document

    doc = Document(filepath)
    sheets = doc.sheets
    table = sheets[0].tables[0]  # First table of first sheet

    wb = Workbook()
    ws = wb.active
    ws.title = "Certificates"

    for row_idx, row in enumerate(table.iter_rows(min_row=0), 1):
        for col_idx, cell in enumerate(row, 1):
            value = cell.value if hasattr(cell, 'value') else cell
            if value is not None:
                ws.cell(row=row_idx, column=col_idx).value = value

    return wb, ws


def read_certificates(filepath):
    """Read certificate numbers from column A of an Excel or .numbers file."""
    ext = os.path.splitext(filepath)[1].lower()

    if ext == ".numbers":
        print("   📱 Detected Apple Numbers format, converting...")
        wb, ws = convert_numbers_to_workbook(filepath)
    elif ext in (".xlsx", ".xls"):
        wb = load_workbook(filepath)
        ws = wb.active
    else:
        print(f"   ❌ Unsupported file format: {ext}")
        print("   Supported formats: .xlsx, .numbers")
        sys.exit(1)

    certificates = []
    start_row = 1

    # Check if first row is a header
    first_cell = ws.cell(row=1, column=1).value
    if first_cell and isinstance(first_cell, str) and not str(first_cell).strip().isdigit():
        start_row = 2  # Skip header row

    for row in range(start_row, ws.max_row + 1):
        cert_value = ws.cell(row=row, column=1).value
        if cert_value is not None and str(cert_value).strip():
            certificates.append({
                "row": row,
                "number": str(cert_value).strip(),
            })

    return wb, ws, certificates, start_row


def style_output_excel(ws, start_row, has_header):
    """Apply professional styling to the output Excel sheet."""
    # Define styles
    header_font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
    header_fill = PatternFill(start_color="2B579A", end_color="2B579A", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")

    data_font = Font(name="Calibri", size=11)
    data_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    success_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    error_fill = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")

    # Style header row
    if has_header:
        for col in range(1, 7):
            cell = ws.cell(row=1, column=col)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border

        # Set headers
        headers = {
            1: "Certificate Number",
            2: "Investor Name",
            3: "Claimed Amount",
            4: "Eligible Refund",
            5: "Claim Status",
            6: "Paid to Bank?",
        }
        for col, header in headers.items():
            ws.cell(row=1, column=col).value = header

    for row in range(start_row, ws.max_row + 1):
        for col in range(1, 7):
            cell = ws.cell(row=row, column=col)
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = thin_border

        # Color-code the "Paid to Bank?" column
        bank_cell = ws.cell(row=row, column=6)
        if bank_cell.value:
            bank_str = str(bank_cell.value).upper()
            if "YES" in bank_str:
                bank_cell.fill = success_fill
            elif "REJECTED" in bank_str or "N/A" in bank_str or "INVALID" in bank_str:
                bank_cell.fill = error_fill

    # Set column widths
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 50
    ws.column_dimensions["F"].width = 22


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="PACL Certificate Status Checker — Automates checking "
                    "certificate refund status from an Excel file."
    )
    parser.add_argument(
        "input_file",
        help="Path to the input file (.xlsx or .numbers) with certificate numbers in column A",
    )
    parser.add_argument(
        "--output", "-o",
        help="Path for the output Excel file (default: <input>_status.xlsx)",
        default=None,
    )
    parser.add_argument(
        "--delay", "-d",
        type=float,
        default=DELAY_BETWEEN_REQUESTS,
        help=f"Delay between requests in seconds (default: {DELAY_BETWEEN_REQUESTS})",
    )

    args = parser.parse_args()

    input_file = args.input_file
    if not os.path.exists(input_file):
        print(f"❌ Error: File '{input_file}' not found.")
        sys.exit(1)

    # Determine output file name (always .xlsx)
    if args.output:
        output_file = args.output
    else:
        name, _ = os.path.splitext(input_file)
        output_file = f"{name}_status.xlsx"

    print("=" * 60)
    print("  PACL Certificate Status Checker")
    print("=" * 60)
    print(f"  Input file  : {input_file}")
    print(f"  Output file : {output_file}")
    print()

    # Read certificates
    print("📂 Reading certificates from Excel...")
    wb, ws, certificates, start_row = read_certificates(input_file)

    if not certificates:
        print("❌ No certificate numbers found in the Excel file.")
        print("   Make sure certificate numbers are in column A.")
        sys.exit(1)

    total = len(certificates)
    print(f"   Found {total} certificate(s) to check.\n")

    # Ensure headers exist
    has_header = start_row == 2
    if has_header:
        ws.cell(row=1, column=2).value = "Investor Name"
        ws.cell(row=1, column=3).value = "Claimed Amount"
        ws.cell(row=1, column=4).value = "Eligible Refund"
        ws.cell(row=1, column=5).value = "Claim Status"
        ws.cell(row=1, column=6).value = "Paid to Bank?"

    # Create session
    print("🌐 Connecting to SEBI PACL Refund website...")
    try:
        session, initial_captcha, token = create_session()
        print("   ✅ Connected successfully.\n")
    except Exception as e:
        print(f"   ❌ Failed to connect: {e}")
        sys.exit(1)

    # Process each certificate
    print("🔍 Checking certificate statuses...\n")
    success_count = 0
    error_count = 0

    for i, cert in enumerate(certificates, 1):
        cert_num = cert["number"]
        row = cert["row"]

        print(f"  [{i}/{total}] Certificate: {cert_num} ", end="", flush=True)

        # Retry logic
        result = None
        for attempt in range(1, MAX_RETRIES + 1):
            try:
                result = check_certificate_status(session, cert_num, token)
                break
            except requests.exceptions.RequestException as e:
                if attempt < MAX_RETRIES:
                    print(f"\n         ⚠️  Attempt {attempt} failed, retrying in {RETRY_DELAY}s...", end="", flush=True)
                    time.sleep(RETRY_DELAY)
                    # Refresh session on connection errors
                    try:
                        session, initial_captcha, token = create_session()
                    except Exception:
                        pass
                else:
                    result = {"status": f"ERROR: Failed after {MAX_RETRIES} attempts: {str(e)}", "details": str(e), "is_error": True}

        # Extract and write structured data to separate columns
        investor_name = result.get("investor_name", "")
        claimed_amount = result.get("claimed_amount", "")
        eligible_refund = result.get("eligible_refund", "")
        claim_status = result.get("claim_status", "")
        paid_to_bank = result.get("paid_to_bank", "N/A")
        is_error = result.get("is_error", False)

        ws.cell(row=row, column=2).value = investor_name
        ws.cell(row=row, column=3).value = claimed_amount
        ws.cell(row=row, column=4).value = eligible_refund
        ws.cell(row=row, column=5).value = claim_status
        ws.cell(row=row, column=6).value = paid_to_bank

        if is_error or "invalid" in claim_status.lower():
            error_count += 1
            print(f"→ ⚠️  {claim_status}")
        else:
            success_count += 1
            print(f"→ ✅ {investor_name} | {claimed_amount} | {paid_to_bank}")

        # Rate limiting
        if i < total:
            time.sleep(args.delay)

    # Style the output
    style_output_excel(ws, start_row, has_header)

    # Save results
    print(f"\n💾 Saving results to '{output_file}'...")
    wb.save(output_file)

    # Summary
    print()
    print("=" * 60)
    print("  Summary")
    print("=" * 60)
    print(f"  Total certificates : {total}")
    print(f"  ✅ Successful      : {success_count}")
    print(f"  ❌ Errors          : {error_count}")
    print(f"  📁 Output saved to : {output_file}")
    print("=" * 60)
    print("\nDone! ✨")


if __name__ == "__main__":
    main()
