#!/usr/bin/env python3
"""Quick test to see the full HTML response from the API."""
import requests
from bs4 import BeautifulSoup

BASE_URL = "https://www.sebipaclrefund.co.in"
ENQUIRY_URL = f"{BASE_URL}/Refund/Enquiry"
NEW_CAPTCHA_URL = f"{BASE_URL}/Refund/GetNewCaptcha"
CLAIM_DETAILS_URL = f"{BASE_URL}/Refund/GetInvestorClaimDetails"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36",
    "Accept": "*/*",
    "X-Requested-With": "XMLHttpRequest",
    "Referer": ENQUIRY_URL,
}

session = requests.Session()
session.headers.update(HEADERS)

# Get session
resp = session.get(ENQUIRY_URL, timeout=30)
print("Page status:", resp.status_code)

# Get captcha
captcha = session.get(NEW_CAPTCHA_URL, timeout=30).text.strip().strip('"')
print("Captcha:", captcha)

# Try a certificate
payload = {
    "CertificateNumber": "1234567890",
    "txtCaptcha_Value": captcha,
    "hdf_CaptchaValue": captcha,
}

resp = session.post(CLAIM_DETAILS_URL, data=payload, timeout=30)
print("\nResponse status:", resp.status_code)
print("Content-Type:", resp.headers.get("Content-Type"))
print("\n--- Full Response ---")
print(resp.text)
print("\n--- Parsed HTML ---")
soup = BeautifulSoup(resp.text, "html.parser")
# Get all text
text = soup.get_text(separator=" | ", strip=True)
print(text)

# Look for table data
tds = soup.find_all("td")
for td in tds:
    print(f"TD: {td.get_text(strip=True)}")

# Look for bold text
bolds = soup.find_all("b")
for b in bolds:
    print(f"BOLD: {b.get_text(strip=True)}")
