"""
Email handler module for the Email-to-Excel Order Processor.
Handles IMAP connection, email searching, and attachment downloading.
"""

import imaplib
import email
from email import message
from email.header import decode_header
from datetime import datetime, timedelta
from pathlib import Path
from typing import List, Dict, Optional, Set
import logging
import os

logger = logging.getLogger(__name__)


class EmailHandler:
    """Handles email operations including connection, search, and attachment download."""
    
    def __init__(self, config):
        """
        Initialize email handler with configuration.
        
        Args:
            config: Config instance with email settings
        """
        self.config = config
        self.imap_conn = None
        self.processed_ids = self._load_processed_ids()
    
    def _load_processed_ids(self) -> Set[str]:
        """Load previously processed message IDs from file."""
        ids = set()
        if self.config.processed_ids_file.exists():
            try:
                with open(self.config.processed_ids_file, 'r', encoding='utf-8') as f:
                    ids = set(line.strip() for line in f if line.strip())
            except Exception as e:
                logger.warning(f"Could not load processed IDs: {e}")
        return ids
    
    def _save_processed_id(self, message_id: str):
        """Save a message ID to the processed list."""
        self.processed_ids.add(message_id)
        try:
            with open(self.config.processed_ids_file, 'a', encoding='utf-8') as f:
                f.write(f"{message_id}\n")
        except Exception as e:
            logger.error(f"Could not save processed ID: {e}")
    
    def connect(self) -> bool:
        """
        Connect to IMAP server over SSL.
        
        Returns:
            True if connection successful, False otherwise
        """
        try:
            logger.info(f"Connecting to {self.config.email_host}:{self.config.email_port}")
            
            # Use IMAP4_SSL for secure connection
            self.imap_conn = imaplib.IMAP4_SSL(
                self.config.email_host, 
                self.config.email_port
            )
            
            # Login
            self.imap_conn.login(self.config.email_user, self.config.email_pass)
            logger.info("Successfully logged in")
            
            # Select folder
            status, messages = self.imap_conn.select(self.config.search_folder, readonly=False)
            if status != 'OK':
                logger.error(f"Could not select folder {self.config.search_folder}")
                return False
            
            logger.info(f"Selected folder: {self.config.search_folder}")
            return True
            
        except imaplib.IMAP4.error as e:
            logger.error(f"IMAP connection error: {e}")
            return False
        except Exception as e:
            logger.error(f"Unexpected error during connection: {e}")
            return False
    
    def disconnect(self):
        """Disconnect from IMAP server."""
        if self.imap_conn:
            try:
                self.imap_conn.close()
                self.imap_conn.logout()
                logger.info("Disconnected from IMAP server")
            except Exception as e:
                logger.warning(f"Error during disconnect: {e}")
    
    def _build_search_query(self) -> str:
        """
        Build IMAP search query based on keywords and date range.
        
        Returns:
            IMAP search query string
        """
        # Calculate date threshold
        date_threshold = datetime.now() - timedelta(days=self.config.days_back)
        date_str = date_threshold.strftime('%d-%b-%Y')
        
        # Build keyword OR query
        keyword_queries = []
        for keyword in self.config.keywords:
            # Search in both SUBJECT and BODY
            keyword_queries.append(f'(SUBJECT "{keyword}")')
            keyword_queries.append(f'(BODY "{keyword}")')
        
        keyword_part = ' OR '.join(keyword_queries)
        
        # Combine with date criteria
        # Note: SINCE means emails from that date onwards
        query = f'(SINCE {date_str}) ({keyword_part})'
        
        logger.debug(f"Search query: {query}")
        return query
    
    def search_emails(self) -> List[int]:
        """
        Search for emails matching criteria.
        
        Returns:
            List of email sequence numbers
        """
        if not self.imap_conn:
            logger.error("Not connected to IMAP server")
            return []
        
        try:
            query = self._build_search_query()
            logger.info(f"Searching emails with query: {query}")
            
            status, data = self.imap_conn.search(None, query)
            
            if status != 'OK':
                logger.error("Search failed")
                return []
            
            # Parse email IDs
            email_ids = []
            if data[0]:
                email_ids = [int(x) for x in data[0].split()]
            
            logger.info(f"Found {len(email_ids)} matching emails")
            return email_ids
            
        except Exception as e:
            logger.error(f"Error searching emails: {e}")
            return []
    
    def _decode_mime_words(self, text: str) -> str:
        """Decode MIME encoded words in email headers."""
        if not text:
            return ""
        
        decoded_parts = []
        for part, encoding in decode_header(text):
            if isinstance(part, bytes):
                try:
                    decoded_parts.append(part.decode(encoding or 'utf-8', errors='replace'))
                except (UnicodeDecodeError, LookupError):
                    decoded_parts.append(part.decode('utf-8', errors='replace'))
            else:
                decoded_parts.append(part)
        
        return ''.join(decoded_parts)
    
    def fetch_email(self, email_id: int) -> Optional[Dict]:
        """
        Fetch email data by ID.
        
        Args:
            email_id: Email sequence number
            
        Returns:
            Dictionary with email data or None if failed
        """
        if not self.imap_conn:
            return None
        
        try:
            status, msg_data = self.imap_conn.fetch(str(email_id), '(RFC822)')
            
            if status != 'OK':
                logger.error(f"Failed to fetch email {email_id}")
                return None
            
            # Parse email
            raw_email = email.message_from_bytes(msg_data[0][1])
            
            # Get message ID for deduplication
            message_id = raw_email.get('Message-ID', f'local_{email_id}')
            
            # Check if already processed
            if message_id in self.processed_ids:
                logger.debug(f"Email {message_id} already processed, skipping")
                return None
            
            # Decode subject
            subject = self._decode_mime_words(raw_email.get('Subject', ''))
            from_addr = self._decode_mime_words(raw_email.get('From', ''))
            date_str = raw_email.get('Date', '')
            
            logger.info(f"Processing email {email_id}: {subject[:50]}...")
            
            return {
                'id': email_id,
                'message_id': message_id,
                'subject': subject,
                'from': from_addr,
                'date': date_str,
                'raw': raw_email
            }
            
        except Exception as e:
            logger.error(f"Error fetching email {email_id}: {e}")
            return None
    
    def _has_pdf_attachment(self, msg: message.Message) -> bool:
        """Check if email has PDF attachments."""
        if msg.is_multipart():
            for part in msg.walk():
                content_type = part.get_content_type()
                content_disposition = str(part.get('Content-Disposition', ''))
                
                if (content_type == 'application/pdf' or 
                    (content_disposition.lower().startswith('attachment') and 
                     part.get_filename() and 
                     part.get_filename().lower().endswith('.pdf'))):
                    return True
        return False
    
    def download_attachments(self, email_data: Dict) -> List[Dict]:
        """
        Download PDF attachments from an email.
        
        Args:
            email_data: Dictionary containing email raw message
            
        Returns:
            List of dictionaries with attachment info
        """
        attachments = []
        msg = email_data['raw']
        
        try:
            if msg.is_multipart():
                for part in msg.walk():
                    content_type = part.get_content_type()
                    content_disposition = str(part.get('Content-Disposition', ''))
                    
                    # Check if this is a PDF attachment
                    is_pdf = (
                        content_type == 'application/pdf' or
                        (content_disposition.lower().startswith('attachment') and
                         part.get_filename() and
                         part.get_filename().lower().endswith('.pdf'))
                    )
                    
                    if is_pdf:
                        filename = part.get_filename()
                        if not filename:
                            filename = f"attachment_{email_data['id']}_{len(attachments)}.pdf"
                        
                        # Decode filename if needed
                        filename = self._decode_mime_words(filename)
                        
                        # Sanitize filename
                        filename = "".join(c for c in filename if c.isalnum() or c in " ._-").strip()
                        
                        # Save attachment
                        filepath = self.config.attachments_dir / filename
                        
                        try:
                            payload = part.get_payload(decode=True)
                            if payload:
                                with open(filepath, 'wb') as f:
                                    f.write(payload)
                                
                                attachment_info = {
                                    'filename': filename,
                                    'filepath': str(filepath),
                                    'email_id': email_data['id'],
                                    'message_id': email_data['message_id'],
                                    'subject': email_data['subject'],
                                    'size': len(payload)
                                }
                                attachments.append(attachment_info)
                                logger.info(f"Downloaded attachment: {filename} ({len(payload)} bytes)")
                            else:
                                logger.warning(f"Empty payload for attachment: {filename}")
                                
                        except Exception as e:
                            logger.error(f"Error saving attachment {filename}: {e}")
                            
            elif msg.get_content_type() == 'application/pdf':
                # Handle case where entire email is a PDF
                filename = msg.get_filename() or f"email_{email_data['id']}.pdf"
                filename = self._decode_mime_words(filename)
                filename = "".join(c for c in filename if c.isalnum() or c in " ._-").strip()
                
                filepath = self.config.attachments_dir / filename
                
                payload = msg.get_payload(decode=True)
                if payload:
                    with open(filepath, 'wb') as f:
                        f.write(payload)
                    
                    attachment_info = {
                        'filename': filename,
                        'filepath': str(filepath),
                        'email_id': email_data['id'],
                        'message_id': email_data['message_id'],
                        'subject': email_data['subject'],
                        'size': len(payload)
                    }
                    attachments.append(attachment_info)
                    logger.info(f"Downloaded PDF email as: {filename}")
                    
        except Exception as e:
            logger.error(f"Error downloading attachments: {e}")
        
        return attachments
    
    def process_emails(self) -> List[Dict]:
        """
        Main method to search and download all matching emails with PDFs.
        
        Returns:
            List of all downloaded attachments with metadata
        """
        all_attachments = []
        
        # Search for emails
        email_ids = self.search_emails()
        
        if not email_ids:
            logger.info("No matching emails found")
            return all_attachments
        
        # Process each email
        for email_id in email_ids:
            email_data = self.fetch_email(email_id)
            
            if email_data is None:
                continue
            
            # Check if email has PDF attachments
            if not self._has_pdf_attachment(email_data['raw']):
                logger.debug(f"Email {email_id} has no PDF attachments, skipping")
                self._save_processed_id(email_data['message_id'])
                continue
            
            # Download attachments
            attachments = self.download_attachments(email_data)
            all_attachments.extend(attachments)
            
            # Mark as processed
            self._save_processed_id(email_data['message_id'])
        
        logger.info(f"Total attachments downloaded: {len(all_attachments)}")
        return all_attachments


def process_local_pdfs(config) -> List[Dict]:
    """
    Process local PDFs in sample_pdfs directory for demo mode.
    
    Args:
        config: Config instance
        
    Returns:
        List of attachment info dictionaries
    """
    attachments = []
    sample_dir = config.sample_pdfs_dir
    
    if not sample_dir.exists():
        logger.warning(f"Sample PDFs directory does not exist: {sample_dir}")
        return attachments
    
    pdf_files = list(sample_dir.glob('*.pdf'))
    
    if not pdf_files:
        logger.warning(f"No PDF files found in {sample_dir}")
        return attachments
    
    logger.info(f"Found {len(pdf_files)} PDF files in sample directory")
    
    for pdf_path in pdf_files:
        # Copy to attachments directory for processing
        dest_path = config.attachments_dir / pdf_path.name
        try:
            import shutil
            shutil.copy2(pdf_path, dest_path)
            
            attachment_info = {
                'filename': pdf_path.name,
                'filepath': str(dest_path),
                'email_id': 0,
                'message_id': f'local_{pdf_path.name}',
                'subject': f'Demo: {pdf_path.name}',
                'size': pdf_path.stat().st_size
            }
            attachments.append(attachment_info)
            logger.info(f"Copied sample PDF: {pdf_path.name}")
            
        except Exception as e:
            logger.error(f"Error copying {pdf_path}: {e}")
    
    return attachments
