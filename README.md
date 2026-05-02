# Intelligent Email-to-Excel Order Processor

A robust, automated system that connects to an IMAP email server, identifies order-related emails containing PDF invoices/bills, extracts structured data using intelligent parsing/OCR, and exports the consolidated data into a formatted Excel spreadsheet and CSV backups.

## Features

- **Secure Configuration**: Uses `.env` file for credential management (supports Gmail App Passwords)
- **Email Ingestion**: Connects via IMAP over SSL with configurable search criteria
- **Intelligent PDF Extraction**: 
  - Layer 1: Text extraction using `pdfplumber`
  - Layer 2: Pattern matching with Regex
  - Layer 3: OCR fallback using Tesseract for scanned PDFs
- **Multi-Sheet Excel Export**: Summary, Line Items, and Error logs
- **CSV Backup**: Raw CSV exports for database import
- **Deduplication**: Tracks processed Message-IDs to avoid re-processing
- **Demo Mode**: Test with local PDFs without connecting to email

## Project Structure

```
email_order_processor/
├── main.py                 # Main execution flow
├── config.py               # Configuration management
├── email_handler.py        # Email ingestion module
├── pdf_extractor.py        # Intelligent PDF extraction
├── excel_exporter.py       # Excel/CSV export module
├── .env                    # Environment variables (create from .env.example)
├── .env.example            # Example environment file
├── requirements.txt        # Python dependencies
├── README.md               # This file
├── attachments/            # Temporary attachment storage
├── csv_export/             # CSV backup output
├── logs/                   # Log files
└── sample_pdfs/            # Sample PDFs for demo mode
```

## Installation

### 1. Clone and Setup Virtual Environment

```bash
cd /workspace
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
pip install -r requirements.txt
```

### 2. Install Tesseract OCR (Required for scanned PDFs)

#### Ubuntu/Debian:
```bash
sudo apt-get update
sudo apt-get install tesseract-ocr
sudo apt-get install libtesseract-dev
```

#### macOS:
```bash
brew install tesseract
```

#### Windows:
Download and install from: https://github.com/tesseract-ocr/tesseract/releases

**Note**: If Tesseract is installed in a non-standard location, set the path:
```bash
export TESSERACT_CMD=/path/to/tesseract
```

### 3. Configure Environment Variables

Copy the example environment file and edit it:

```bash
cp .env.example .env
```

Edit `.env` with your credentials:

```env
EMAIL_HOST=imap.gmail.com
EMAIL_PORT=993
EMAIL_USER=your_email@gmail.com
EMAIL_PASS=your_app_password_here
SEARCH_FOLDER=INBOX
DAYS_BACK=7
OUTPUT_FILE=orders_export.xlsx
KEYWORDS=Order,Invoice,Bill,PO
CLEANUP_ATTACHMENTS=true
```

## Gmail App Password Setup

1. Go to your Google Account: https://myaccount.google.com/
2. Select **Security** from the left menu
3. Enable **2-Step Verification** if not already enabled
4. Go back to Security → **App passwords**
5. Select app: "Mail" and device: "Other (Custom name)"
6. Click **Generate**
7. Copy the 16-character password and paste it in `.env` as `EMAIL_PASS`

## Usage

### Normal Mode (Connect to Email)

```bash
python main.py
```

### Demo Mode (Local PDFs Only)

```bash
python main.py --demo
```

Place your sample PDFs in the `sample_pdfs/` directory before running demo mode.

### With Custom Configuration

```bash
# Edit .env file to change:
# - DAYS_BACK: Number of days to search back
# - KEYWORDS: Comma-separated list of keywords
# - CLEANUP_ATTACHMENTS: true/false to delete temp files
```

## Output Files

### Excel File (`orders_export.xlsx`)

Contains three sheets:

1. **Summary**: One row per invoice
   - Vendor Name, Invoice Date, Invoice Number, Total Amount, Currency, Status

2. **Line Items**: Detailed breakdown
   - Invoice Number, Item Description, Quantity, Unit Price, Total

3. **Errors/Logs**: Failed processing records
   - Filename, Error Message, Timestamp

### CSV Files (`csv_export/`)

- `summary.csv`: Summary data
- `line_items.csv`: Line item details
- `errors.csv`: Error logs

## Logging

Logs are written to `logs/order_processor.log` with rotation (max 5 files, 10MB each).

Check logs for:
- Connection status
- Emails processed
- PDFs extracted
- Errors and warnings

## Extracted Data Schema

The system normalizes data into this structure:

```python
{
    "vendor_name": str,
    "invoice_date": str,
    "invoice_number": str,
    "total_amount": float,
    "currency": str,
    "line_items": [
        {
            "description": str,
            "qty": int,
            "unit_price": float,
            "total": float
        }
    ]
}
```

## Troubleshooting

### Common Issues

1. **IMAP Connection Failed**
   - Verify EMAIL_HOST and EMAIL_PORT
   - Ensure IMAP is enabled in your email provider settings
   - Check firewall rules

2. **Authentication Failed**
   - Use App Password, not regular password (for Gmail)
   - Ensure 2FA is enabled for Gmail

3. **No PDFs Found**
   - Check KEYWORDS match your email subjects
   - Verify DAYS_BACK covers the date range
   - Confirm emails have PDF attachments

4. **OCR Not Working**
   - Verify Tesseract installation: `tesseract --version`
   - Check Tesseract path in system PATH

5. **Encoding Issues**
   - The system uses UTF-8 encoding by default
   - Check logs for specific encoding errors

## License

MIT License

## Contributing

Feel free to submit issues and enhancement requests!
