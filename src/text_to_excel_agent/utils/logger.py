"""
Logging configuration and utilities for the Text to Excel Agent.

This module provides comprehensive logging functionality with support for
console and file logging, log rotation, structured logging, and performance monitoring.
"""

import logging
import logging.handlers
import sys
import os
from pathlib import Path
from typing import Optional, Dict, Any
import json
import time
from functools import wraps
from datetime import datetime

from .exceptions import TextToExcelError


class StructuredFormatter(logging.Formatter):
    """
    Custom formatter that outputs structured JSON logs for better parsing and analysis.
    """
    
    def format(self, record: logging.LogRecord) -> str:
        """
        Format log record as structured JSON.
        
        Args:
            record: Log record to format
            
        Returns:
            str: Formatted log message as JSON string
        """
        log_data = {
            "timestamp": datetime.fromtimestamp(record.created).isoformat(),
            "level": record.levelname,
            "logger": record.name,
            "message": record.getMessage(),
            "module": record.module,
            "function": record.funcName,
            "line": record.lineno
        }
        
        # Add exception information if present
        if record.exc_info:
            log_data["exception"] = {
                "type": record.exc_info[0].__name__,
                "message": str(record.exc_info[1]),
                "traceback": self.formatException(record.exc_info)
            }
        
        # Add extra fields if present
        if hasattr(record, 'extra_fields'):
            log_data.update(record.extra_fields)
        
        return json.dumps(log_data, ensure_ascii=False)


class ColoredConsoleFormatter(logging.Formatter):
    """
    Custom formatter that adds colors to console output for better readability.
    """
    
    # Color codes for different log levels
    COLORS = {
        'DEBUG': '\033[36m',    # Cyan
        'INFO': '\033[32m',     # Green
        'WARNING': '\033[33m',  # Yellow
        'ERROR': '\033[31m',    # Red
        'CRITICAL': '\033[35m', # Magenta
        'RESET': '\033[0m'      # Reset
    }
    
    def format(self, record: logging.LogRecord) -> str:
        """
        Format log record with colors for console output.
        
        Args:
            record: Log record to format
            
        Returns:
            str: Formatted and colored log message
        """
        # Get color for log level
        color = self.COLORS.get(record.levelname, self.COLORS['RESET'])
        reset = self.COLORS['RESET']
        
        # Format the message
        formatted = super().format(record)
        
        # Add colors only if output is a terminal
        if hasattr(sys.stderr, 'isatty') and sys.stderr.isatty():
            return f"{color}{formatted}{reset}"
        
        return formatted


class PerformanceLogger:
    """
    Context manager and decorator for performance logging.
    """
    
    def __init__(self, operation_name: str, logger: Optional[logging.Logger] = None,
                 log_level: int = logging.INFO):
        """
        Initialize performance logger.
        
        Args:
            operation_name: Name of the operation being timed
            logger: Logger instance to use (defaults to root logger)
            log_level: Log level for performance messages
        """
        self.operation_name = operation_name
        self.logger = logger or logging.getLogger(__name__)
        self.log_level = log_level
        self.start_time = None
        self.end_time = None
    
    def __enter__(self):
        """Start timing the operation."""
        self.start_time = time.time()
        self.logger.log(self.log_level, f"Starting operation: {self.operation_name}")
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        """End timing and log the duration."""
        self.end_time = time.time()
        duration = self.end_time - self.start_time
        
        if exc_type is None:
            self.logger.log(
                self.log_level,
                f"Completed operation: {self.operation_name} in {duration:.3f}s"
            )
        else:
            self.logger.error(
                f"Failed operation: {self.operation_name} after {duration:.3f}s - {exc_val}"
            )
    
    def __call__(self, func):
        """Use as a decorator."""
        @wraps(func)
        def wrapper(*args, **kwargs):
            with PerformanceLogger(f"{func.__name__}", self.logger, self.log_level):
                return func(*args, **kwargs)
        return wrapper


def setup_logging(level: int = logging.INFO, 
                 log_file: Optional[str] = None,
                 max_file_size: int = 10 * 1024 * 1024,  # 10MB
                 backup_count: int = 5,
                 enable_console: bool = True,
                 structured_format: bool = False,
                 logger_name: Optional[str] = None) -> logging.Logger:
    """
    Set up comprehensive logging configuration.
    
    Args:
        level: Logging level (DEBUG, INFO, WARNING, ERROR, CRITICAL)
        log_file: Path to log file (optional)
        max_file_size: Maximum size of log file before rotation
        backup_count: Number of backup files to keep
        enable_console: Whether to enable console logging
        structured_format: Whether to use structured JSON format
        logger_name: Name of the logger (defaults to root logger)
        
    Returns:
        logging.Logger: Configured logger instance
    """
    # Get or create logger
    logger = logging.getLogger(logger_name)
    logger.setLevel(level)
    
    # Clear existing handlers to avoid duplicates
    logger.handlers.clear()
    
    # Create formatters
    if structured_format:
        formatter = StructuredFormatter()
        console_formatter = StructuredFormatter()
    else:
        formatter = logging.Formatter(
            '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        )
        console_formatter = ColoredConsoleFormatter(
            '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        )
    
    # Set up console handler
    if enable_console:
        console_handler = logging.StreamHandler(sys.stderr)
        console_handler.setLevel(level)
        console_handler.setFormatter(console_formatter)
        logger.addHandler(console_handler)
    
    # Set up file handler with rotation
    if log_file:
        log_path = Path(log_file)
        log_path.parent.mkdir(parents=True, exist_ok=True)
        
        file_handler = logging.handlers.RotatingFileHandler(
            log_file,
            maxBytes=max_file_size,
            backupCount=backup_count,
            encoding='utf-8'
        )
        file_handler.setLevel(level)
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)
    
    # Prevent propagation to avoid duplicate messages
    logger.propagate = False
    
    return logger


def get_logger(name: str) -> logging.Logger:
    """
    Get a logger instance with the specified name.
    
    Args:
        name: Logger name (typically __name__)
        
    Returns:
        logging.Logger: Logger instance
    """
    return logging.getLogger(name)


def log_function_call(logger: Optional[logging.Logger] = None, 
                     log_level: int = logging.DEBUG,
                     log_args: bool = True,
                     log_result: bool = True):
    """
    Decorator to log function calls with arguments and results.
    
    Args:
        logger: Logger instance to use
        log_level: Log level for function call messages
        log_args: Whether to log function arguments
        log_result: Whether to log function result
        
    Returns:
        Decorator function
    """
    def decorator(func):
        nonlocal logger
        if logger is None:
            logger = logging.getLogger(func.__module__)
        
        @wraps(func)
        def wrapper(*args, **kwargs):
            # Log function entry
            if log_args:
                logger.log(log_level, f"Calling {func.__name__} with args={args}, kwargs={kwargs}")
            else:
                logger.log(log_level, f"Calling {func.__name__}")
            
            try:
                # Call the function
                result = func(*args, **kwargs)
                
                # Log successful completion
                if log_result:
                    logger.log(log_level, f"{func.__name__} returned: {result}")
                else:
                    logger.log(log_level, f"{func.__name__} completed successfully")
                
                return result
                
            except Exception as e:
                # Log exception
                logger.error(f"{func.__name__} raised {type(e).__name__}: {e}")
                raise
        
        return wrapper
    return decorator


def log_exception(logger: Optional[logging.Logger] = None):
    """
    Decorator to log exceptions with full traceback.
    
    Args:
        logger: Logger instance to use
        
    Returns:
        Decorator function
    """
    def decorator(func):
        nonlocal logger
        if logger is None:
            logger = logging.getLogger(func.__module__)
        
        @wraps(func)
        def wrapper(*args, **kwargs):
            try:
                return func(*args, **kwargs)
            except Exception as e:
                logger.exception(f"Exception in {func.__name__}: {e}")
                raise
        
        return wrapper
    return decorator


class LogContext:
    """
    Context manager for adding extra fields to log messages.
    """
    
    def __init__(self, logger: logging.Logger, **extra_fields):
        """
        Initialize log context.
        
        Args:
            logger: Logger instance
            **extra_fields: Additional fields to add to log messages
        """
        self.logger = logger
        self.extra_fields = extra_fields
        self.old_factory = None
    
    def __enter__(self):
        """Enter the context and set up extra fields."""
        self.old_factory = logging.getLogRecordFactory()
        
        def record_factory(*args, **kwargs):
            record = self.old_factory(*args, **kwargs)
            record.extra_fields = self.extra_fields
            return record
        
        logging.setLogRecordFactory(record_factory)
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        """Exit the context and restore original factory."""
        logging.setLogRecordFactory(self.old_factory)


def configure_third_party_loggers(level: int = logging.WARNING):
    """
    Configure third-party library loggers to reduce noise.
    
    Args:
        level: Log level for third-party loggers
    """
    # Common third-party loggers that can be noisy
    noisy_loggers = [
        'urllib3',
        'requests',
        'httpx',
        'anthropic',
        'openai',
        'boto3',
        'botocore',
        'matplotlib',
        'PIL'
    ]
    
    for logger_name in noisy_loggers:
        logging.getLogger(logger_name).setLevel(level)


def create_audit_logger(log_file: str) -> logging.Logger:
    """
    Create a dedicated audit logger for security and compliance.
    
    Args:
        log_file: Path to audit log file
        
    Returns:
        logging.Logger: Configured audit logger
    """
    audit_logger = logging.getLogger('audit')
    audit_logger.setLevel(logging.INFO)
    
    # Create audit log directory
    log_path = Path(log_file)
    log_path.parent.mkdir(parents=True, exist_ok=True)
    
    # Set up file handler with rotation
    handler = logging.handlers.RotatingFileHandler(
        log_file,
        maxBytes=50 * 1024 * 1024,  # 50MB
        backupCount=10,
        encoding='utf-8'
    )
    
    # Use structured format for audit logs
    formatter = StructuredFormatter()
    handler.setFormatter(formatter)
    
    audit_logger.addHandler(handler)
    audit_logger.propagate = False
    
    return audit_logger


# Performance monitoring utilities
def time_function(func):
    """Simple decorator to time function execution."""
    @wraps(func)
    def wrapper(*args, **kwargs):
        start_time = time.time()
        try:
            result = func(*args, **kwargs)
            return result
        finally:
            end_time = time.time()
            duration = end_time - start_time
            logger = logging.getLogger(func.__module__)
            logger.debug(f"{func.__name__} executed in {duration:.3f}s")
    return wrapper


# Module-level logger for this module
_logger = logging.getLogger(__name__)