"""
Configuration management for the Email-to-Excel Order Processor.
Loads environment variables and provides configuration settings.
"""

import os
from pathlib import Path
from dotenv import load_dotenv
from typing import List


class Config:
    """Configuration manager for the order processor."""
    
    def __init__(self, env_path: str = None):
        """
        Initialize configuration from .env file.
        
        Args:
            env_path: Path to .env file. If None, searches in current directory.
        """
        if env_path:
            load_dotenv(env_path)
        else:
            load_dotenv()
        
        # Email Configuration
        self.email_host = os.getenv('EMAIL_HOST', 'imap.gmail.com')
        self.email_port = int(os.getenv('EMAIL_PORT', '993'))
        self.email_user = os.getenv('EMAIL_USER', '')
        self.email_pass = os.getenv('EMAIL_PASS', '')
        self.search_folder = os.getenv('SEARCH_FOLDER', 'INBOX')
        self.days_back = int(os.getenv('DAYS_BACK', '7'))
        
        # Output Configuration
        self.output_file = os.getenv('OUTPUT_FILE', 'orders_export.xlsx')
        self.keywords = self._parse_keywords(os.getenv('KEYWORDS', 'Order,Invoice,Bill,PO'))
        
        # Cleanup Configuration
        self.cleanup_attachments = os.getenv('CLEANUP_ATTACHMENTS', 'true').lower() == 'true'
        
        # Demo Mode
        self.demo_mode = os.getenv('DEMO_MODE', 'false').lower() == 'true'
        
        # Paths
        self.base_dir = Path(__file__).parent
        self.attachments_dir = self.base_dir / 'attachments'
        self.csv_export_dir = self.base_dir / 'csv_export'
        self.logs_dir = self.base_dir / 'logs'
        self.sample_pdfs_dir = self.base_dir / 'sample_pdfs'
        self.processed_ids_file = self.base_dir / '.processed_ids'
        
        # Ensure directories exist
        self._ensure_directories()
    
    def _parse_keywords(self, keywords_str: str) -> List[str]:
        """Parse comma-separated keywords into a list."""
        if not keywords_str:
            return []
        return [kw.strip() for kw in keywords_str.split(',') if kw.strip()]
    
    def _ensure_directories(self):
        """Ensure all required directories exist."""
        for directory in [self.attachments_dir, self.csv_export_dir, self.logs_dir, 
                          self.sample_pdfs_dir]:
            directory.mkdir(parents=True, exist_ok=True)
    
    def validate(self) -> tuple[bool, List[str]]:
        """
        Validate configuration settings.
        
        Returns:
            Tuple of (is_valid, list of error messages)
        """
        errors = []
        
        if not self.demo_mode:
            if not self.email_user:
                errors.append("EMAIL_USER is required")
            if not self.email_pass:
                errors.append("EMAIL_PASS is required")
            if not self.email_host:
                errors.append("EMAIL_HOST is required")
        
        if self.days_back < 1:
            errors.append("DAYS_BACK must be at least 1")
        
        if not self.keywords:
            errors.append("At least one KEYWORD is required")
        
        return len(errors) == 0, errors
    
    def __repr__(self) -> str:
        """String representation of config (without sensitive data)."""
        return (f"Config(email_host={self.email_host}, email_user={self.email_user}, "
                f"search_folder={self.search_folder}, days_back={self.days_back}, "
                f"demo_mode={self.demo_mode})")


# Global config instance (lazy loading)
_config = None


def get_config(env_path: str = None) -> Config:
    """
    Get or create the global configuration instance.
    
    Args:
        env_path: Optional path to .env file
        
    Returns:
        Config instance
    """
    global _config
    if _config is None:
        _config = Config(env_path)
    return _config


def reload_config(env_path: str = None) -> Config:
    """
    Force reload of configuration.
    
    Args:
        env_path: Optional path to .env file
        
    Returns:
        New Config instance
    """
    global _config
    _config = Config(env_path)
    return _config
