"""
Intelligent PDF extraction module for the Email-to-Excel Order Processor.
Implements a three-layer strategy:
1. Text extraction using pdfplumber
2. Pattern matching with Regex
3. OCR fallback using Tesseract
"""

import re
import logging
from pathlib import Path
from typing import Dict, List, Optional, Any
from datetime import datetime

logger = logging.getLogger(__name__)


class PDFExtractor:
    """Extracts structured data from PDF invoices using multiple strategies."""
    
    # Common patterns for field extraction
    PATTERNS = {
        'invoice_number': [
            r'Invoice\s*#?\s*:?\s*([A-Z0-9\-]+)',
            r'Invoice\s+No\.?\s*:?\s*([A-Z0-9\-]+)',
            r'Inv\s*#?\s*:?\s*([A-Z0-9\-]+)',
            r'BILL\s*#?\s*:?\s*([A-Z0-9\-]+)',
            r'Order\s*#?\s*:?\s*([A-Z0-9\-]+)',
        ],
        'total_amount': [
            r'Total\s*:?\s*\$?\s*([\d,]+\.?\d*)',
            r'Grand\s*Total\s*:?\s*\$?\s*([\d,]+\.?\d*)',
            r'Amount\s*Due\s*:?\s*\$?\s*([\d,]+\.?\d*)',
            r'Balance\s*Due\s*:?\s*\$?\s*([\d,]+\.?\d*)',
            r'TOTAL\s*:?\s*\$?\s*([\d,]+\.?\d*)',
        ],
        'invoice_date': [
            r'Date\s*:?\s*(\d{1,2}[-/]\d{1,2}[-/]\d{2,4})',
            r'Invoice\s*Date\s*:?\s*(\d{1,2}[-/]\d{1,2}[-/]\d{2,4})',
            r'Dated?\s*:?\s*(\d{1,2}[-/]\d{1,2}[-/]\d{2,4})',
            r'(\d{1,2}[-/]\d{1,2}[-/]\d{2,4})',
        ],
        'vendor_name': [
            r'^([A-Z][A-Za-z\s&,.]+(?:Inc|LLC|Ltd|Corp|Company|Co)\.?)',
            r'From\s*:?\s*([A-Z][A-Za-z\s&,.]+)',
            r'Vendor\s*:?\s*([A-Z][A-Za-z\s&,.]+)',
        ],
        'currency': [
            r'\$\s*[\d,]+\.?\d*',  # USD
            r'€\s*[\d,]+\.?\d*',  # EUR
            r'£\s*[\d,]+\.?\d*',  # GBP
            r'[\d,]+\.?\d*\s*(USD|EUR|GBP|CAD|AUD)',
        ]
    }
    
    def __init__(self):
        """Initialize the PDF extractor."""
        self._tesseract_available = None
    
    def _check_tesseract(self) -> bool:
        """Check if Tesseract OCR is available."""
        if self._tesseract_available is not None:
            return self._tesseract_available
        
        try:
            import pytesseract
            # Try to run tesseract --version
            pytesseract.get_tesseract_version()
            self._tesseract_available = True
            logger.debug("Tesseract OCR is available")
        except Exception as e:
            logger.warning(f"Tesseract OCR not available: {e}")
            self._tesseract_available = False
        
        return self._tesseract_available
    
    def extract_text_with_pdfplumber(self, filepath: str) -> str:
        """
        Extract text from PDF using pdfplumber (Layer 1).
        
        Args:
            filepath: Path to PDF file
            
        Returns:
            Extracted text string
        """
        try:
            import pdfplumber
            
            text_parts = []
            with pdfplumber.open(filepath) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text_parts.append(page_text)
            
            full_text = '\n'.join(text_parts)
            logger.debug(f"Extracted {len(full_text)} characters using pdfplumber")
            return full_text
            
        except Exception as e:
            logger.warning(f"pdfplumber extraction failed: {e}")
            return ""
    
    def extract_tables_with_pdfplumber(self, filepath: str) -> List[List[str]]:
        """
        Extract tables from PDF using pdfplumber.
        
        Args:
            filepath: Path to PDF file
            
        Returns:
            List of tables (each table is a list of rows)
        """
        try:
            import pdfplumber
            
            tables = []
            with pdfplumber.open(filepath) as pdf:
                for page in pdf.pages:
                    page_tables = page.extract_tables()
                    if page_tables:
                        tables.extend(page_tables)
            
            logger.debug(f"Extracted {len(tables)} tables using pdfplumber")
            return tables
            
        except Exception as e:
            logger.warning(f"Table extraction failed: {e}")
            return []
    
    def extract_ocr(self, filepath: str) -> str:
        """
        Extract text from PDF using OCR (Layer 3 fallback).
        
        Args:
            filepath: Path to PDF file
            
        Returns:
            Extracted text string
        """
        if not self._check_tesseract():
            logger.error("Tesseract OCR is not available")
            return ""
        
        try:
            import pytesseract
            from pdf2image import convert_from_path
            from PIL import Image
            
            logger.info(f"Running OCR on {filepath}")
            
            # Convert PDF pages to images
            images = convert_from_path(filepath, dpi=300)
            
            text_parts = []
            for i, image in enumerate(images):
                # Run OCR on each page
                page_text = pytesseract.image_to_string(image, lang='eng')
                text_parts.append(page_text)
                logger.debug(f"OCR completed for page {i + 1}")
            
            full_text = '\n'.join(text_parts)
            logger.info(f"OCR extracted {len(full_text)} characters")
            return full_text
            
        except Exception as e:
            logger.error(f"OCR extraction failed: {e}")
            return ""
    
    def _extract_field(self, text: str, field_name: str) -> Optional[str]:
        """
        Extract a specific field from text using regex patterns.
        
        Args:
            text: Full text content
            field_name: Name of field to extract
            
        Returns:
            Extracted value or None
        """
        patterns = self.PATTERNS.get(field_name, [])
        
        for pattern in patterns:
            match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
            if match:
                value = match.group(1).strip()
                logger.debug(f"Found {field_name}: {value}")
                return value
        
        return None
    
    def _parse_amount(self, amount_str: str) -> Optional[float]:
        """
        Parse amount string to float.
        
        Args:
            amount_str: String like "$1,234.56" or "1234.56"
            
        Returns:
            Float value or None
        """
        if not amount_str:
            return None
        
        try:
            # Remove currency symbols and commas
            cleaned = re.sub(r'[^\d.]', '', amount_str)
            return float(cleaned)
        except (ValueError, TypeError):
            logger.warning(f"Could not parse amount: {amount_str}")
            return None
    
    def _detect_currency(self, text: str) -> str:
        """
        Detect currency from text.
        
        Args:
            text: Full text content
            
        Returns:
            Currency code (default: USD)
        """
        if '$' in text:
            return 'USD'
        elif '€' in text:
            return 'EUR'
        elif '£' in text:
            return 'GBP'
        
        # Check for currency codes
        for code in ['USD', 'EUR', 'GBP', 'CAD', 'AUD']:
            if code in text.upper():
                return code
        
        return 'USD'  # Default
    
    def _parse_date(self, date_str: str) -> Optional[str]:
        """
        Parse date string to standardized format.
        
        Args:
            date_str: Date string in various formats
            
        Returns:
            ISO format date string or original
        """
        if not date_str:
            return None
        
        # Common date formats to try
        formats = [
            '%m/%d/%Y', '%d/%m/%Y', '%Y-%m-%d',
            '%m-%d-%Y', '%d-%m-%Y', '%B %d, %Y',
            '%b %d, %Y', '%d %B %Y', '%d %b %Y'
        ]
        
        for fmt in formats:
            try:
                parsed = datetime.strptime(date_str, fmt)
                return parsed.strftime('%Y-%m-%d')
            except ValueError:
                continue
        
        # Return original if no format matches
        return date_str
    
    def _extract_line_items_from_tables(self, tables: List[List[str]]) -> List[Dict]:
        """
        Extract line items from extracted tables.
        
        Args:
            tables: List of tables from pdfplumber
            
        Returns:
            List of line item dictionaries
        """
        line_items = []
        
        # Keywords that indicate line item columns
        item_keywords = ['item', 'description', 'product', 'service', 'part']
        qty_keywords = ['qty', 'quantity', 'count', 'units']
        price_keywords = ['price', 'unit price', 'rate', 'cost']
        total_keywords = ['total', 'amount', 'subtotal', 'line total']
        
        for table in tables:
            if not table or len(table) < 2:
                continue
            
            # Try to find header row
            header_row = None
            for i, row in enumerate(table[:3]):  # Check first 3 rows
                if row:
                    row_text = ' '.join(str(cell).lower() for cell in row if cell)
                    if any(kw in row_text for kw in item_keywords):
                        header_row = i
                        break
            
            if header_row is None:
                continue
            
            headers = [str(h).lower().strip() if h else '' for h in table[header_row]]
            
            # Map columns
            item_col = qty_col = price_col = total_col = None
            
            for j, header in enumerate(headers):
                if any(kw in header for kw in item_keywords):
                    item_col = j
                elif any(kw in header for kw in qty_keywords):
                    qty_col = j
                elif any(kw in header for kw in price_keywords):
                    price_col = j
                elif any(kw in header for kw in total_keywords):
                    total_col = j
            
            # Extract data rows
            for row in table[header_row + 1:]:
                if not row:
                    continue
                
                # Skip rows that look like totals
                row_text = ' '.join(str(cell).lower() for cell in row if cell)
                if 'total' in row_text and 'subtotal' not in row_text:
                    continue
                
                try:
                    item = {}
                    
                    if item_col is not None and item_col < len(row):
                        item['description'] = str(row[item_col]).strip() if row[item_col] else ''
                    
                    if qty_col is not None and qty_col < len(row):
                        qty_str = str(row[qty_col]).strip() if row[qty_col] else '1'
                        try:
                            item['qty'] = int(float(qty_str)) if qty_str else 1
                        except (ValueError, TypeError):
                            item['qty'] = 1
                    else:
                        item['qty'] = 1
                    
                    if price_col is not None and price_col < len(row):
                        price_str = str(row[price_col]).strip() if row[price_col] else '0'
                        item['unit_price'] = self._parse_amount(price_str) or 0.0
                    else:
                        item['unit_price'] = 0.0
                    
                    if total_col is not None and total_col < len(row):
                        total_str = str(row[total_col]).strip() if row[total_col] else '0'
                        item['total'] = self._parse_amount(total_str) or 0.0
                    else:
                        item['total'] = item['qty'] * item['unit_price']
                    
                    # Only add if we have meaningful data
                    if item.get('description') or item.get('total', 0) > 0:
                        line_items.append(item)
                        
                except Exception as e:
                    logger.debug(f"Error parsing line item row: {e}")
                    continue
        
        return line_items
    
    def _extract_line_items_from_text(self, text: str) -> List[Dict]:
        """
        Extract line items using regex patterns from text.
        
        Args:
            text: Full text content
            
        Returns:
            List of line item dictionaries
        """
        line_items = []
        
        # Pattern for typical line item format
        # Matches lines like: "Widget A    2    $10.00    $20.00"
        patterns = [
            r'^(.+?)\s+(\d+)\s+\$?([\d,]+\.?\d*)\s+\$?([\d,]+\.?\d*)$',
            r'^(.+?)\s+x\s*(\d+)\s+@\s*\$?([\d,]+\.?\d*)',
        ]
        
        for line in text.split('\n'):
            line = line.strip()
            if not line:
                continue
            
            # Skip header-like lines
            if any(kw in line.lower() for kw in ['item', 'description', 'qty', 'price', 'total']):
                continue
            
            for pattern in patterns:
                match = re.match(pattern, line, re.IGNORECASE)
                if match:
                    groups = match.groups()
                    item = {
                        'description': groups[0].strip(),
                        'qty': int(groups[1]),
                        'unit_price': self._parse_amount(groups[2]) or 0.0,
                    }
                    
                    if len(groups) > 3:
                        item['total'] = self._parse_amount(groups[3]) or 0.0
                    else:
                        item['total'] = item['qty'] * item['unit_price']
                    
                    line_items.append(item)
                    break
        
        return line_items
    
    def extract(self, filepath: str) -> Dict[str, Any]:
        """
        Main extraction method implementing the three-layer strategy.
        
        Args:
            filepath: Path to PDF file
            
        Returns:
            Dictionary with extracted data following the schema:
            {
                'vendor_name': str,
                'invoice_date': str,
                'invoice_number': str,
                'total_amount': float,
                'currency': str,
                'line_items': list of dicts,
                'raw_text': str,
                'extraction_method': str
            }
        """
        result = {
            'vendor_name': None,
            'invoice_date': None,
            'invoice_number': None,
            'total_amount': None,
            'currency': 'USD',
            'line_items': [],
            'raw_text': '',
            'extraction_method': 'none',
            'filepath': filepath,
            'filename': Path(filepath).name
        }
        
        logger.info(f"Starting extraction from {filepath}")
        
        # Layer 1: Try pdfplumber text extraction
        text = self.extract_text_with_pdfplumber(filepath)
        
        if not text or len(text.strip()) < 50:
            logger.info("Layer 1 (pdfplumber) returned insufficient text, trying OCR")
            
            # Layer 3: OCR fallback (skip Layer 2 regex on empty text)
            text = self.extract_ocr(filepath)
            result['extraction_method'] = 'ocr'
        else:
            result['extraction_method'] = 'pdfplumber'
        
        if not text:
            logger.error(f"No text could be extracted from {filepath}")
            return result
        
        result['raw_text'] = text
        
        # Extract fields using regex patterns (Layer 2 concept applied to extracted text)
        result['vendor_name'] = self._extract_field(text, 'vendor_name')
        result['invoice_number'] = self._extract_field(text, 'invoice_number')
        
        # Extract and parse date
        date_str = self._extract_field(text, 'invoice_date')
        result['invoice_date'] = self._parse_date(date_str) if date_str else None
        
        # Extract and parse total amount
        total_str = self._extract_field(text, 'total_amount')
        result['total_amount'] = self._parse_amount(total_str)
        
        # Detect currency
        result['currency'] = self._detect_currency(text)
        
        # Extract line items from tables
        tables = self.extract_tables_with_pdfplumber(filepath)
        if tables:
            result['line_items'] = self._extract_line_items_from_tables(tables)
        
        # Fallback: try text-based line item extraction
        if not result['line_items']:
            result['line_items'] = self._extract_line_items_from_text(text)
        
        # Log summary
        logger.info(
            f"Extraction complete: vendor={result['vendor_name']}, "
            f"invoice={result['invoice_number']}, total={result['total_amount']}, "
            f"items={len(result['line_items'])}"
        )
        
        return result


def extract_pdf(filepath: str) -> Dict[str, Any]:
    """
    Convenience function to extract data from a PDF file.
    
    Args:
        filepath: Path to PDF file
        
    Returns:
        Dictionary with extracted data
    """
    extractor = PDFExtractor()
    return extractor.extract(filepath)
