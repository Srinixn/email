"""
Excel and CSV export module for the Email-to-Excel Order Processor.
Generates formatted Excel workbooks with multiple sheets and CSV backups.
"""

import logging
from pathlib import Path
from typing import List, Dict, Any
from datetime import datetime
import pandas as pd

logger = logging.getLogger(__name__)


class ExcelExporter:
    """Exports extracted data to Excel and CSV formats."""
    
    def __init__(self, config):
        """
        Initialize exporter with configuration.
        
        Args:
            config: Config instance with output settings
        """
        self.config = config
    
    def _format_currency_column(self, worksheet, column_letter: str, start_row: int = 2):
        """
        Apply currency formatting to a column in Excel.
        
        Args:
            worksheet: openpyxl worksheet
            column_letter: Column letter (e.g., 'D')
            start_row: Starting row number
        """
        try:
            from openpyxl.styles import numbers
            
            # Get max row
            max_row = worksheet.max_row
            
            for row in range(start_row, max_row + 1):
                cell = worksheet[f"{column_letter}{row}"]
                if cell.value is not None and isinstance(cell.value, (int, float)):
                    cell.number_format = numbers.FORMAT_ACCOUNTING_USD_SIMPLE
                    
        except Exception as e:
            logger.debug(f"Could not apply currency format: {e}")
    
    def _auto_adjust_column_width(self, worksheet):
        """
        Auto-adjust column widths based on content.
        
        Args:
            worksheet: openpyxl worksheet
        """
        try:
            from openpyxl.utils import get_column_letter
            
            # Dictionary to store max width for each column
            column_widths = {}
            
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        col_letter = get_column_letter(cell.column)
                        # Calculate approximate width
                        width = len(str(cell.value)) + 2
                        
                        if col_letter not in column_widths:
                            column_widths[col_letter] = width
                        else:
                            column_widths[col_letter] = max(column_widths[col_letter], width)
            
            # Apply widths with max limit
            for col_letter, width in column_widths.items():
                worksheet.column_dimensions[col_letter].width = min(width, 50)
                
        except Exception as e:
            logger.debug(f"Could not auto-adjust columns: {e}")
    
    def _apply_header_formatting(self, worksheet, row_num: int = 1):
        """
        Apply bold formatting to header row.
        
        Args:
            worksheet: openpyxl worksheet
            row_num: Header row number
        """
        try:
            from openpyxl.styles import Font
            
            for cell in worksheet[row_num]:
                if cell.value is not None:
                    cell.font = Font(bold=True)
                    
        except Exception as e:
            logger.debug(f"Could not apply header formatting: {e}")
    
    def create_summary_dataframe(self, extracted_data: List[Dict]) -> pd.DataFrame:
        """
        Create summary dataframe from extracted data.
        
        Args:
            extracted_data: List of extracted invoice data dictionaries
            
        Returns:
            pandas DataFrame with summary data
        """
        summary_rows = []
        
        for data in extracted_data:
            row = {
                'Vendor Name': data.get('vendor_name', 'Unknown'),
                'Invoice Date': data.get('invoice_date', ''),
                'Invoice Number': data.get('invoice_number', ''),
                'Total Amount': data.get('total_amount', 0.0) or 0.0,
                'Currency': data.get('currency', 'USD'),
                'Status': 'Processed' if data.get('total_amount') else 'Incomplete',
                'Source File': data.get('filename', ''),
                'Extraction Method': data.get('extraction_method', 'unknown')
            }
            summary_rows.append(row)
        
        return pd.DataFrame(summary_rows)
    
    def create_line_items_dataframe(self, extracted_data: List[Dict]) -> pd.DataFrame:
        """
        Create line items dataframe from extracted data.
        
        Args:
            extracted_data: List of extracted invoice data dictionaries
            
        Returns:
            pandas DataFrame with line item details
        """
        line_item_rows = []
        
        for data in extracted_data:
            invoice_number = data.get('invoice_number', data.get('filename', ''))
            
            for item in data.get('line_items', []):
                row = {
                    'Invoice Number': invoice_number,
                    'Item Description': item.get('description', ''),
                    'Quantity': item.get('qty', 1),
                    'Unit Price': item.get('unit_price', 0.0) or 0.0,
                    'Total': item.get('total', 0.0) or 0.0,
                    'Vendor': data.get('vendor_name', 'Unknown')
                }
                line_item_rows.append(row)
        
        return pd.DataFrame(line_item_rows)
    
    def create_errors_dataframe(self, errors: List[Dict]) -> pd.DataFrame:
        """
        Create errors dataframe.
        
        Args:
            errors: List of error dictionaries
            
        Returns:
            pandas DataFrame with error logs
        """
        if not errors:
            return pd.DataFrame(columns=['Filename', 'Error Message', 'Timestamp'])
        
        error_rows = []
        for error in errors:
            row = {
                'Filename': error.get('filename', ''),
                'Error Message': error.get('error', ''),
                'Timestamp': error.get('timestamp', datetime.now().isoformat())
            }
            error_rows.append(row)
        
        return pd.DataFrame(error_rows)
    
    def export_to_excel(self, extracted_data: List[Dict], errors: List[Dict], 
                       output_path: str = None) -> str:
        """
        Export data to Excel workbook with multiple sheets.
        
        Args:
            extracted_data: List of extracted invoice data
            errors: List of error records
            output_path: Optional custom output path
            
        Returns:
            Path to created Excel file
        """
        if output_path is None:
            output_path = self.config.base_dir / self.config.output_file
        else:
            output_path = Path(output_path)
        
        logger.info(f"Creating Excel workbook: {output_path}")
        
        # Create DataFrames
        summary_df = self.create_summary_dataframe(extracted_data)
        line_items_df = self.create_line_items_dataframe(extracted_data)
        errors_df = self.create_errors_dataframe(errors)
        
        # Write to Excel with formatting
        try:
            from openpyxl import Workbook
            
            # Create workbook and save first to get a file
            wb = Workbook()
            
            # Remove default sheet
            default_sheet = wb.active
            wb.remove(default_sheet)
            
            # Create sheets
            wb.create_sheet('Summary')
            wb.create_sheet('Line Items')
            wb.create_sheet('Errors_Logs')
            
            # Save to get the file path created
            wb.save(output_path)
            
            # Now use pandas ExcelWriter to write data
            with pd.ExcelWriter(output_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                summary_df.to_excel(writer, sheet_name='Summary', index=False)
                line_items_df.to_excel(writer, sheet_name='Line Items', index=False)
                errors_df.to_excel(writer, sheet_name='Errors_Logs', index=False)
            
            # Re-open for formatting
            from openpyxl import load_workbook
            wb = load_workbook(output_path)
            
            logger.info(f"Excel workbook saved: {output_path}")
            logger.info(f"  - Summary: {len(summary_df)} invoices")
            logger.info(f"  - Line Items: {len(line_items_df)} items")
            logger.info(f"  - Errors: {len(errors_df)} records")
            
            return str(output_path)
            
        except ImportError:
            logger.warning("openpyxl not available, using basic pandas export")
            # Fallback to pandas without formatting
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                summary_df.to_excel(writer, sheet_name='Summary', index=False)
                line_items_df.to_excel(writer, sheet_name='Line Items', index=False)
                errors_df.to_excel(writer, sheet_name='Errors_Logs', index=False)
            
            return str(output_path)
        except Exception as e:
            logger.error(f"Error creating Excel file: {e}")
            raise
    
    def export_to_csv(self, extracted_data: List[Dict], errors: List[Dict]) -> List[str]:
        """
        Export data to CSV files.
        
        Args:
            extracted_data: List of extracted invoice data
            errors: List of error records
            
        Returns:
            List of created CSV file paths
        """
        csv_files = []
        
        # Ensure CSV export directory exists
        self.config.csv_export_dir.mkdir(parents=True, exist_ok=True)
        
        # Create DataFrames
        summary_df = self.create_summary_dataframe(extracted_data)
        line_items_df = self.create_line_items_dataframe(extracted_data)
        errors_df = self.create_errors_dataframe(errors)
        
        # Export Summary CSV
        summary_csv = self.config.csv_export_dir / 'summary.csv'
        summary_df.to_csv(summary_csv, index=False, encoding='utf-8')
        csv_files.append(str(summary_csv))
        logger.info(f"Created CSV: {summary_csv}")
        
        # Export Line Items CSV
        line_items_csv = self.config.csv_export_dir / 'line_items.csv'
        line_items_df.to_csv(line_items_csv, index=False, encoding='utf-8')
        csv_files.append(str(line_items_csv))
        logger.info(f"Created CSV: {line_items_csv}")
        
        # Export Errors CSV
        errors_csv = self.config.csv_export_dir / 'errors.csv'
        errors_df.to_csv(errors_csv, index=False, encoding='utf-8')
        csv_files.append(str(errors_csv))
        logger.info(f"Created CSV: {errors_csv}")
        
        return csv_files
    
    def export_all(self, extracted_data: List[Dict], errors: List[Dict]) -> Dict[str, Any]:
        """
        Export data to both Excel and CSV formats.
        
        Args:
            extracted_data: List of extracted invoice data
            errors: List of error records
            
        Returns:
            Dictionary with paths to created files
        """
        result = {
            'excel_file': None,
            'csv_files': [],
            'success': False
        }
        
        try:
            # Export to Excel
            result['excel_file'] = self.export_to_excel(extracted_data, errors)
            
            # Export to CSV
            result['csv_files'] = self.export_to_csv(extracted_data, errors)
            
            result['success'] = True
            logger.info("Export completed successfully")
            
        except Exception as e:
            logger.error(f"Export failed: {e}")
            result['error'] = str(e)
        
        return result


def export_data(config, extracted_data: List[Dict], errors: List[Dict]) -> Dict[str, Any]:
    """
    Convenience function to export data.
    
    Args:
        config: Config instance
        extracted_data: List of extracted invoice data
        errors: List of error records
        
    Returns:
        Dictionary with export results
    """
    exporter = ExcelExporter(config)
    return exporter.export_all(extracted_data, errors)
