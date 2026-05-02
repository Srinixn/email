#!/usr/bin/env python3
"""
Main execution flow for the Intelligent Email-to-Excel Order Processor.

This script orchestrates the entire process:
1. Initialize logging and load configuration
2. Connect to email server (or use demo mode)
3. Download PDF attachments
4. Extract data from PDFs
5. Export to Excel and CSV
6. Generate summary report
"""

import sys
import argparse
import logging
from logging.handlers import RotatingFileHandler
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Any

from config import get_config, Config
from email_handler import EmailHandler, process_local_pdfs
from pdf_extractor import PDFExtractor
from excel_exporter import ExcelExporter


def setup_logging(config: Config) -> logging.Logger:
    """
    Configure logging with file rotation.
    
    Args:
        config: Configuration instance
        
    Returns:
        Logger instance
    """
    logger = logging.getLogger()
    logger.setLevel(logging.DEBUG)
    
    # Clear existing handlers
    logger.handlers = []
    
    # Create logs directory
    config.logs_dir.mkdir(parents=True, exist_ok=True)
    
    # File handler with rotation
    log_file = config.logs_dir / 'order_processor.log'
    file_handler = RotatingFileHandler(
        log_file,
        maxBytes=10 * 1024 * 1024,  # 10MB
        backupCount=5
    )
    file_handler.setLevel(logging.DEBUG)
    
    # Console handler
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    
    # Formatter
    formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    
    file_handler.setFormatter(formatter)
    console_handler.setFormatter(formatter)
    
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    
    return logger


def cleanup_attachments(config: Config):
    """
    Clean up temporary attachment files.
    
    Args:
        config: Configuration instance
    """
    if not config.cleanup_attachments:
        return
    
    try:
        for file_path in config.attachments_dir.glob('*'):
            if file_path.is_file():
                file_path.unlink()
        logging.info("Cleaned up temporary attachment files")
    except Exception as e:
        logging.warning(f"Error cleaning up attachments: {e}")


def print_summary_report(extracted_data: List[Dict], errors: List[Dict], 
                         export_results: Dict[str, Any]):
    """
    Print a summary report to the console.
    
    Args:
        extracted_data: List of extracted invoice data
        errors: List of error records
        export_results: Dictionary with export results
    """
    print("\n" + "=" * 60)
    print("ORDER PROCESSING SUMMARY REPORT")
    print("=" * 60)
    print(f"Generated at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("-" * 60)
    
    # Processing statistics
    total_processed = len(extracted_data)
    successful = sum(1 for d in extracted_data if d.get('total_amount') is not None)
    incomplete = total_processed - successful
    total_errors = len(errors)
    
    print(f"\n📊 PROCESSING STATISTICS:")
    print(f"   Total PDFs Processed: {total_processed}")
    print(f"   Successfully Extracted: {successful}")
    print(f"   Incomplete Data: {incomplete}")
    print(f"   Errors: {total_errors}")
    
    # Financial summary
    if successful > 0:
        total_amount = sum(d.get('total_amount', 0) or 0 for d in extracted_data)
        currencies = set(d.get('currency', 'USD') for d in extracted_data if d.get('total_amount'))
        
        print(f"\n💰 FINANCIAL SUMMARY:")
        print(f"   Total Amount: ${total_amount:,.2f}")
        print(f"   Currencies: {', '.join(currencies)}")
    
    # Vendor summary
    vendors = {}
    for d in extracted_data:
        vendor = d.get('vendor_name', 'Unknown')
        if vendor not in vendors:
            vendors[vendor] = {'count': 0, 'total': 0}
        vendors[vendor]['count'] += 1
        vendors[vendor]['total'] += d.get('total_amount', 0) or 0
    
    if vendors:
        print(f"\n🏢 VENDOR BREAKDOWN:")
        for vendor, stats in sorted(vendors.items(), key=lambda x: x[1]['total'], reverse=True)[:10]:
            print(f"   {vendor}: {stats['count']} invoices, ${stats['total']:,.2f}")
    
    # Export results
    print(f"\n📁 EXPORT RESULTS:")
    if export_results.get('success'):
        print(f"   ✅ Excel File: {export_results.get('excel_file', 'N/A')}")
        for csv_file in export_results.get('csv_files', []):
            print(f"   ✅ CSV File: {csv_file}")
    else:
        print(f"   ❌ Export failed: {export_results.get('error', 'Unknown error')}")
    
    # Errors
    if errors:
        print(f"\n⚠️  ERRORS ENCOUNTERED:")
        for error in errors[:5]:  # Show first 5 errors
            print(f"   • {error.get('filename', 'Unknown')}: {error.get('error', 'Unknown')}")
        if len(errors) > 5:
            print(f"   ... and {len(errors) - 5} more errors")
    
    print("\n" + "=" * 60)
    print("Processing complete!")
    print("=" * 60 + "\n")


def run_demo_mode(config: Config, logger: logging.Logger) -> Dict[str, Any]:
    """
    Run the processor in demo mode using local PDFs.
    
    Args:
        config: Configuration instance
        logger: Logger instance
        
    Returns:
        Dictionary with processing results
    """
    logger.info("Running in DEMO mode with local PDFs")
    
    results = {
        'attachments': [],
        'extracted_data': [],
        'errors': [],
        'export_results': {}
    }
    
    # Process local PDFs
    logger.info(f"Looking for PDFs in: {config.sample_pdfs_dir}")
    attachments = process_local_pdfs(config)
    
    if not attachments:
        logger.warning("No PDF files found in sample_pdfs directory")
        print("\n⚠️  No PDF files found in sample_pdfs/ directory.")
        print("Please add some sample PDF invoices to test the system.\n")
        return results
    
    results['attachments'] = attachments
    logger.info(f"Found {len(attachments)} PDF files for processing")
    
    # Extract data from each PDF
    extractor = PDFExtractor()
    
    for attachment in attachments:
        try:
            logger.info(f"Extracting data from: {attachment['filename']}")
            
            extracted = extractor.extract(attachment['filepath'])
            
            # Add metadata
            extracted['email_subject'] = attachment.get('subject', '')
            extracted['processed_at'] = datetime.now().isoformat()
            
            results['extracted_data'].append(extracted)
            
            # Check for extraction issues
            if not extracted.get('total_amount'):
                logger.warning(f"Incomplete extraction for {attachment['filename']}")
                
        except Exception as e:
            logger.error(f"Error extracting {attachment['filename']}: {e}")
            results['errors'].append({
                'filename': attachment['filename'],
                'error': str(e),
                'timestamp': datetime.now().isoformat()
            })
    
    # Export results
    logger.info("Exporting data to Excel and CSV")
    exporter = ExcelExporter(config)
    results['export_results'] = exporter.export_all(
        results['extracted_data'],
        results['errors']
    )
    
    # Cleanup
    cleanup_attachments(config)
    
    return results


def run_email_mode(config: Config, logger: logging.Logger) -> Dict[str, Any]:
    """
    Run the processor in normal mode connecting to email server.
    
    Args:
        config: Configuration instance
        logger: Logger instance
        
    Returns:
        Dictionary with processing results
    """
    logger.info("Running in EMAIL mode")
    
    results = {
        'attachments': [],
        'extracted_data': [],
        'errors': [],
        'export_results': {}
    }
    
    # Connect to email server
    email_handler = EmailHandler(config)
    
    if not email_handler.connect():
        logger.error("Failed to connect to email server")
        results['errors'].append({
            'filename': 'N/A',
            'error': 'Failed to connect to email server',
            'timestamp': datetime.now().isoformat()
        })
        return results
    
    try:
        # Process emails and download attachments
        logger.info("Searching and downloading email attachments")
        attachments = email_handler.process_emails()
        
        if not attachments:
            logger.info("No new emails with PDF attachments found")
            print("\nℹ️  No new emails with PDF attachments found.")
            return results
        
        results['attachments'] = attachments
        logger.info(f"Downloaded {len(attachments)} PDF attachments")
        
        # Extract data from each PDF
        extractor = PDFExtractor()
        
        for attachment in attachments:
            try:
                logger.info(f"Extracting data from: {attachment['filename']}")
                
                extracted = extractor.extract(attachment['filepath'])
                
                # Add metadata
                extracted['email_subject'] = attachment.get('subject', '')
                extracted['email_from'] = attachment.get('from_addr', '')
                extracted['processed_at'] = datetime.now().isoformat()
                
                results['extracted_data'].append(extracted)
                
                # Check for extraction issues
                if not extracted.get('total_amount'):
                    logger.warning(f"Incomplete extraction for {attachment['filename']}")
                    
            except Exception as e:
                logger.error(f"Error extracting {attachment['filename']}: {e}")
                results['errors'].append({
                    'filename': attachment['filename'],
                    'error': str(e),
                    'timestamp': datetime.now().isoformat()
                })
        
        # Export results
        logger.info("Exporting data to Excel and CSV")
        exporter = ExcelExporter(config)
        results['export_results'] = exporter.export_all(
            results['extracted_data'],
            results['errors']
        )
        
    finally:
        # Disconnect from email server
        email_handler.disconnect()
        
        # Cleanup attachments
        cleanup_attachments(config)
    
    return results


def main():
    """Main entry point."""
    # Parse command line arguments
    parser = argparse.ArgumentParser(
        description='Intelligent Email-to-Excel Order Processor',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python main.py              # Run in normal mode (connect to email)
  python main.py --demo       # Run in demo mode (local PDFs only)
  python main.py --env .env   # Use custom .env file
        """
    )
    
    parser.add_argument(
        '--demo',
        action='store_true',
        help='Run in demo mode using local PDFs instead of connecting to email'
    )
    
    parser.add_argument(
        '--env',
        type=str,
        default=None,
        help='Path to .env file (default: .env in current directory)'
    )
    
    parser.add_argument(
        '--no-cleanup',
        action='store_true',
        help='Do not delete temporary attachment files after processing'
    )
    
    args = parser.parse_args()
    
    # Load configuration
    try:
        config = get_config(args.env)
        
        # Override cleanup setting if specified
        if args.no_cleanup:
            config.cleanup_attachments = False
        
        # Force demo mode if flag is set
        if args.demo:
            config.demo_mode = True
            
    except Exception as e:
        print(f"Error loading configuration: {e}")
        sys.exit(1)
    
    # Validate configuration
    is_valid, errors = config.validate()
    if not is_valid:
        print("Configuration errors:")
        for error in errors:
            print(f"  • {error}")
        sys.exit(1)
    
    # Setup logging
    logger = setup_logging(config)
    logger.info("=" * 60)
    logger.info("Starting Order Processor")
    logger.info(f"Configuration: {config}")
    logger.info(f"Demo Mode: {config.demo_mode}")
    logger.info("=" * 60)
    
    # Run processor
    try:
        if config.demo_mode:
            results = run_demo_mode(config, logger)
        else:
            results = run_email_mode(config, logger)
        
        # Print summary report
        print_summary_report(
            results.get('extracted_data', []),
            results.get('errors', []),
            results.get('export_results', {})
        )
        
        # Exit with appropriate code
        if results.get('errors') and not results.get('extracted_data'):
            sys.exit(1)
        else:
            sys.exit(0)
            
    except KeyboardInterrupt:
        logger.warning("Process interrupted by user")
        print("\n⚠️  Process interrupted by user")
        sys.exit(130)
    except Exception as e:
        logger.exception(f"Unexpected error: {e}")
        print(f"\n❌ Unexpected error: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
