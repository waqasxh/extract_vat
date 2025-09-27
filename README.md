# VAT Invoice Extractor

A Python console application that extracts VAT amounts and dates from PDF invoices in the Awasm and EK folders, then creates an Excel report with results sorted by date and totals.

## Features

- Extracts VAT amounts from PDF invoices using multiple regex patterns
- Extracts dates from filenames and PDF content
- Processes PDF files in Awasm and EK folders (ignores Archive folder)
- Creates Excel report with data sorted by date
- Includes totals by folder and grand total
- Supports multiple date formats and VAT amount patterns

## Installation

1. Make sure you have Python 3.7+ installed
2. Install required packages:
   ```
   pip install -r requirements.txt
   ```

## Usage

### Basic Usage

Run the extractor with default settings (processes current workspace):

```
python vat_extractor.py
```

### With Custom Parameters

```
python vat_extractor.py --workspace "path/to/workspace" --output "custom_report.xlsx"
```

### Parameters

- `--workspace` or `-w`: Path to workspace containing Awasm and EK folders (default: current directory)
- `--output` or `-o`: Output Excel filename (default: vat_summary.xlsx)

## File Structure Expected

```
Workspace/
├── Awasm/
│   ├── *.pdf (Awasm invoice files)
├── EK/
│   ├── *.pdf (EK Wholesale invoice files)
└── Archive/ (ignored)
```

## Date Extraction

The application extracts dates from:

1. **EK filenames**: Pattern like "Invoice 61132 from EK WHOLESALE LTD - 23_01_2025.pdf"
2. **Awasm filenames**: Pattern like "CRGB010011-69795-250616GBP.pdf" (YYMMDD format)
3. **PDF content**: Various date patterns in the invoice text

## VAT Extraction

The application uses specialized extraction methods for different invoice types:

### EK Files (EK Wholesale):

- **Primary pattern**: Looks for "Total VAT Amount" text followed by the VAT value on the next line
- This ensures accurate extraction from the standardized EK invoice format
- Example: "Total VAT Amount" on one line, "£51.60" on the next line

### Awasm Files:

Uses multiple regex patterns including:

- VAT: £123.45
- V.A.T. £123.45
- Value Added Tax: £123.45
- Tax Amount: £123.45
- VAT @ 20%: £123.45
- Total VAT: £123.45

### Fallback Patterns:

If the primary extraction fails, the application tries the general regex patterns as backup.

## Output

The Excel report includes:

- Filename
- Folder (Awasm/EK)
- Date (formatted as DD/MM/YYYY)
- VAT Amount (formatted as currency)
- Totals section with Awasm total, EK total, and grand total

## Logging

The application provides detailed logging showing:

- Files being processed
- Extracted dates and VAT amounts
- Warnings for files with missing data
- Summary totals

## Error Handling

- Skips files that cannot be read
- Warns about files with no extractable VAT amounts or dates
- Continues processing even if some files fail
- Provides detailed error messages in logs

## Changelog

### Version 1.1 (2025-09-27)

- **FIXED**: EK file VAT extraction now correctly uses "Total VAT Amount" pattern
- Previously under-reported EK VAT amounts (e.g., £1.00 instead of £18.00)
- EK VAT total corrected from £43.00 to £2,121.37 in sample dataset
- Added specialized extraction logic for EK Wholesale invoice format

### Version 1.0 (Initial Release)

- Basic VAT and date extraction from PDF files
- Excel report generation with sorting and totals
- Support for Awasm and EK folder structures
