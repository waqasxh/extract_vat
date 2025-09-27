#!/usr/bin/env python3
"""
VAT Invoice Extractor
Extracts VAT amounts and dates from PDF invoices in Awasm and EK folders
and creates an Excel file with sorted results and totals.
"""

import os
import re
import pandas as pd
from datetime import datetime
from pathlib import Path
import PyPDF2
import logging
from typing import List, Dict, Tuple, Optional
import argparse

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class VATExtractor:
    """Extracts VAT information from PDF invoices."""
    
    def __init__(self, workspace_path: str):
        """Initialize the VAT extractor with workspace path."""
        self.workspace_path = Path(workspace_path)
        self.awasm_folder = self.workspace_path / "Awasm"
        self.ek_folder = self.workspace_path / "EK"
        self.results: List[Dict] = []
        
    def extract_text_from_pdf(self, pdf_path: Path) -> str:
        """Extract text content from PDF file."""
        try:
            with open(pdf_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                text = ""
                for page in pdf_reader.pages:
                    text += page.extract_text() + "\n"
                return text
        except Exception as e:
            logger.error(f"Error reading PDF {pdf_path}: {e}")
            return ""
    
    def extract_vat_from_text(self, text: str, folder_type: str = "") -> List[float]:
        """Extract VAT amounts from text using regex patterns."""
        vat_amounts = []
        
        # Special handling for EK files - look for "Total VAT Amount" pattern
        if folder_type == "EK":
            lines = text.split('\n')
            for i, line in enumerate(lines):
                if "Total VAT Amount" in line and i > 0:
                    # The actual VAT amount is in the line BEFORE "Total VAT Amount"
                    prev_line = lines[i - 1].strip()
                    # Extract number from the previous line
                    vat_match = re.search(r'[£$€]?\s*([\d,]+\.?\d*)', prev_line)
                    if vat_match:
                        amount_str = vat_match.group(1).replace(',', '')
                        try:
                            amount = float(amount_str)
                            if amount > 0:
                                vat_amounts.append(amount)
                                logger.debug(f"EK VAT found: £{amount} from line '{prev_line}'")
                        except ValueError:
                            continue
        
        # Fallback patterns for other files or if EK pattern fails
        if not vat_amounts:
            vat_patterns = [
                r'VAT\s*[:\s]*[£$€]?\s*([\d,]+\.?\d*)',  # VAT: £123.45
                r'V\.A\.T\.?\s*[:\s]*[£$€]?\s*([\d,]+\.?\d*)',  # V.A.T. £123.45
                r'Value\s+Added\s+Tax\s*[:\s]*[£$€]?\s*([\d,]+\.?\d*)',  # Value Added Tax: £123.45
                r'Tax\s+Amount\s*[:\s]*[£$€]?\s*([\d,]+\.?\d*)',  # Tax Amount: £123.45
                r'VAT\s+@\s+20%\s*[:\s]*[£$€]?\s*([\d,]+\.?\d*)',  # VAT @ 20%: £123.45
                r'(?:^|\n)\s*VAT\s*[£$€]?\s*([\d,]+\.?\d*)',  # Line starting with VAT
                r'Total\s+VAT\s*[:\s]*[£$€]?\s*([\d,]+\.?\d*)',  # Total VAT: £123.45
            ]
            
            for pattern in vat_patterns:
                matches = re.finditer(pattern, text, re.IGNORECASE | re.MULTILINE)
                for match in matches:
                    amount_str = match.group(1).replace(',', '')
                    try:
                        amount = float(amount_str)
                        if amount > 0:  # Only positive amounts
                            vat_amounts.append(amount)
                    except ValueError:
                        continue
        
        return vat_amounts
    
    def extract_date_from_filename(self, filename: str) -> Optional[datetime]:
        """Extract date from filename."""
        # Pattern for EK files: "Invoice 61132 from EK WHOLESALE LTD - 23_01_2025.pdf"
        ek_pattern = r'(\d{2})_(\d{2})_(\d{4})'
        # Pattern for Awasm files: "CRGB010011-69795-250616GBP.pdf" (YYMMDD format)
        awasm_pattern = r'-(\d{2})(\d{2})(\d{2})GBP'
        
        # Try EK pattern first
        match = re.search(ek_pattern, filename)
        if match:
            day, month, year = match.groups()
            try:
                return datetime(int(year), int(month), int(day))
            except ValueError:
                logger.warning(f"Invalid date in filename: {filename}")
                return None
        
        # Try Awasm pattern
        match = re.search(awasm_pattern, filename)
        if match:
            year_short, month, day = match.groups()
            try:
                # Assuming 25 means 2025, etc.
                year = 2000 + int(year_short)
                return datetime(year, int(month), int(day))
            except ValueError:
                logger.warning(f"Invalid date in filename: {filename}")
                return None
        
        logger.warning(f"Could not extract date from filename: {filename}")
        return None
    
    def extract_date_from_text(self, text: str) -> Optional[datetime]:
        """Extract date from PDF text content."""
        date_patterns = [
            r'Date[:\s]*(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{4})',  # Date: 23/01/2025
            r'Invoice\s+Date[:\s]*(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{4})',  # Invoice Date: 23/01/2025
            r'(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{4})',  # Any date pattern
            r'(\d{1,2}\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+\d{4})',  # 23 January 2025
        ]
        
        for pattern in date_patterns:
            matches = re.finditer(pattern, text, re.IGNORECASE)
            for match in matches:
                date_str = match.group(1)
                try:
                    # Try different date formats
                    for fmt in ['%d/%m/%Y', '%d-%m-%Y', '%d.%m.%Y', '%d %B %Y', '%d %b %Y']:
                        try:
                            return datetime.strptime(date_str, fmt)
                        except ValueError:
                            continue
                except Exception:
                    continue
        
        return None
    
    def process_pdf_file(self, pdf_path: Path, folder_type: str) -> None:
        """Process a single PDF file and extract VAT and date information."""
        logger.info(f"Processing: {pdf_path.name}")
        
        # Extract text from PDF
        text = self.extract_text_from_pdf(pdf_path)
        if not text.strip():
            logger.warning(f"No text extracted from {pdf_path.name}")
            return
        
        # Extract VAT amounts
        vat_amounts = self.extract_vat_from_text(text, folder_type)
        if not vat_amounts:
            logger.warning(f"No VAT amounts found in {pdf_path.name}")
            return
        
        # Extract date (try filename first, then text)
        date = self.extract_date_from_filename(pdf_path.name)
        if not date:
            date = self.extract_date_from_text(text)
        
        if not date:
            logger.warning(f"No date found for {pdf_path.name}")
            return
        
        # Use the largest VAT amount found (assuming it's the total VAT)
        vat_amount = max(vat_amounts)
        
        # Store result
        self.results.append({
            'filename': pdf_path.name,
            'folder': folder_type,
            'date': date,
            'vat_amount': vat_amount,
            'all_vat_amounts': vat_amounts
        })
        
        logger.info(f"Extracted: {pdf_path.name} - Date: {date.strftime('%d/%m/%Y')}, VAT: £{vat_amount:.2f}")
    
    def process_folder(self, folder_path: Path, folder_type: str) -> None:
        """Process all PDF files in a folder."""
        if not folder_path.exists():
            logger.warning(f"Folder not found: {folder_path}")
            return
        
        pdf_files = list(folder_path.glob("*.pdf"))
        logger.info(f"Found {len(pdf_files)} PDF files in {folder_type} folder")
        
        for pdf_file in pdf_files:
            self.process_pdf_file(pdf_file, folder_type)
    
    def create_excel_report(self, output_path: str) -> None:
        """Create Excel report with VAT data sorted by date."""
        if not self.results:
            logger.error("No data to export")
            return
        
        # Convert to DataFrame
        df = pd.DataFrame(self.results)
        df = df.sort_values('date')
        
        # Format date for display
        df['date_str'] = df['date'].dt.strftime('%d/%m/%Y')
        
        # Create summary DataFrame for Excel
        excel_data = df[['filename', 'folder', 'date_str', 'vat_amount']].copy()
        excel_data.columns = ['Filename', 'Folder', 'Date', 'VAT Amount (£)']
        
        # Calculate totals
        total_vat = df['vat_amount'].sum()
        awasm_total = df[df['folder'] == 'Awasm']['vat_amount'].sum()
        ek_total = df[df['folder'] == 'EK']['vat_amount'].sum()
        
        # Create Excel writer
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # Write main data
            excel_data.to_excel(writer, sheet_name='VAT Summary', index=False)
            
            # Get the workbook and worksheet
            workbook = writer.book
            worksheet = writer.sheets['VAT Summary']
            
            # Add totals section
            start_row = len(excel_data) + 3
            worksheet[f'C{start_row}'] = 'TOTALS:'
            worksheet[f'C{start_row + 1}'] = 'Awasm Total:'
            worksheet[f'D{start_row + 1}'] = awasm_total
            worksheet[f'C{start_row + 2}'] = 'EK Total:'
            worksheet[f'D{start_row + 2}'] = ek_total
            worksheet[f'C{start_row + 3}'] = 'Grand Total:'
            worksheet[f'D{start_row + 3}'] = total_vat
            
            # Format currency columns
            from openpyxl.styles import NamedStyle
            currency_style = NamedStyle(name='currency', number_format='£#,##0.00')
            
            # Apply currency formatting to VAT Amount column (D)
            for row in range(2, len(excel_data) + 2):  # Skip header
                worksheet[f'D{row}'].style = currency_style
            
            # Apply currency formatting to totals
            for row in range(start_row + 1, start_row + 4):
                worksheet[f'D{row}'].style = currency_style
            
            # Auto-adjust column widths
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        logger.info(f"Excel report created: {output_path}")
        logger.info(f"Total files processed: {len(self.results)}")
        logger.info(f"Awasm VAT Total: £{awasm_total:.2f}")
        logger.info(f"EK VAT Total: £{ek_total:.2f}")
        logger.info(f"Grand Total VAT: £{total_vat:.2f}")
    
    def run(self, output_filename: str = "vat_summary.xlsx") -> None:
        """Run the VAT extraction process."""
        logger.info("Starting VAT extraction process...")
        
        # Process Awasm folder
        self.process_folder(self.awasm_folder, "Awasm")
        
        # Process EK folder
        self.process_folder(self.ek_folder, "EK")
        
        if self.results:
            # Create Excel report
            output_path = self.workspace_path / output_filename
            self.create_excel_report(str(output_path))
        else:
            logger.error("No VAT data extracted from any files")


def main():
    """Main function to run the VAT extractor."""
    parser = argparse.ArgumentParser(description='Extract VAT information from PDF invoices')
    parser.add_argument('--workspace', '-w', 
                       default=r'd:\Projects\Ecommerce\QBCL\VAT Invoices',
                       help='Path to the workspace containing Awasm and EK folders')
    parser.add_argument('--output', '-o', 
                       default='vat_summary.xlsx',
                       help='Output Excel filename')
    
    args = parser.parse_args()
    
    # Create and run VAT extractor
    extractor = VATExtractor(args.workspace)
    extractor.run(args.output)


if __name__ == "__main__":
    main()