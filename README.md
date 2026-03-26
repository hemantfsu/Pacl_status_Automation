# PACL Certificate Status Checker

Automatically checks the refund status of PACL certificates from an Excel sheet against the [SEBI PACL Refund website](https://www.sebipaclrefund.co.in/Refund/Enquiry).

## Quick Start

### 1. Install Dependencies

```bash
pip3 install -r requirements.txt
```

### 2. Prepare Your Excel File

Create an `.xlsx` file with certificate numbers in **column A**:

| Certificate Number |
|--------------------|
| 1234567890         |
| 0987654321         |
| ...                |

### 3. Run the Script

```bash
python3 pacl_checker.py your_certificates.xlsx
```

The script will create `your_certificates_status.xlsx` with the results.

### Custom Output File

```bash
python3 pacl_checker.py your_certificates.xlsx --output results.xlsx
```

### Adjust Speed

```bash
# Slower (safer for large lists)
python3 pacl_checker.py your_certificates.xlsx --delay 3

# Faster (use carefully)
python3 pacl_checker.py your_certificates.xlsx --delay 0.5
```

## Output

The output Excel file will have:
- **Column A**: Certificate Number (original)
- **Column B**: Status (e.g., claim status, refund info)
- **Column C**: Full API Response (for debugging)

Rows are color-coded:
- 🟢 Green = Successful status retrieved
- 🔴 Red = Error during lookup

## How It Works

1. Reads certificate numbers from your Excel file
2. Connects to the SEBI PACL Refund website
3. Automatically handles the CAPTCHA (no manual entry needed)
4. Queries the status API for each certificate
5. Writes results back to a new Excel file
