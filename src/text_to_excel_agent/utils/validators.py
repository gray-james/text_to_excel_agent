"""
Input validation and sanitization utilities for the Text to Excel Agent.

This module provides comprehensive validation functions for user inputs,
file paths, content sanitization, and security checks.
"""

import os
import re
import mimetypes
from pathlib import Path
from typing import List, Optional, Tuple, Dict, Any, Union
import hashlib
import unicodedata
import logging

from .exceptions import ValidationError, SecurityError


# Constants for validation
MAX_FILENAME_LENGTH = 255
MAX_PATH_LENGTH = 4096
MAX_TEXT_SIZE_MB = 50
ALLOWED_FILE_EXTENSIONS = {'.txt', '.md', '.csv', '.json', '.xlsx', '.xls'}
DANGEROUS_PATTERNS = [
    r'<script[^>]*>.*?</script>',  # Script tags
    r'javascript:',                # JavaScript URLs
    r'vbscript:',                 # VBScript URLs
    r'on\w+\s*=',                # Event handlers
    r'data:text/html',            # Data URLs with HTML
    r'<iframe[^>]*>.*?</iframe>', # Iframes
]

# Compiled regex patterns for performance
DANGEROUS_REGEX = [re.compile(pattern, re.IGNORECASE | re.DOTALL) for pattern in DANGEROUS_PATTERNS]
FILENAME_SAFE_REGEX = re.compile(r'[^\w\-_\.]')
WHITESPACE_REGEX = re.compile(r'\s+')


def validate_input_file(file_path: str) -> bool:
    """
    Validate that an input file exists and is readable.
    
    Args:
        file_path: Path to the input file
        
    Returns:
        bool: True if file is valid, False otherwise
        
    Raises:
        ValidationError: If file validation fails with details
    """
    try:
        path = Path(file_path)
        
        # Check if file exists
        if not path.exists():
            raise ValidationError(
                f"Input file does not exist: {file_path}",
                field="file_path",
                value=file_path,
                constraint="file_exists"
            )
        
        # Check if it's a file (not directory)
        if not path.is_file():
            raise ValidationError(
                f"Path is not a file: {file_path}",
                field="file_path",
                value=file_path,
                constraint="is_file"
            )
        
        # Check file extension
        if path.suffix.lower() not in ALLOWED_FILE_EXTENSIONS:
            raise ValidationError(
                f"Unsupported file extension: {path.suffix}. Allowed: {ALLOWED_FILE_EXTENSIONS}",
                field="file_extension",
                value=path.suffix,
                constraint="allowed_extensions"
            )
        
        # Check file size
        file_size = path.stat().st_size
        max_size = MAX_TEXT_SIZE_MB * 1024 * 1024
        if file_size > max_size:
            raise ValidationError(
                f"File too large: {file_size / (1024*1024):.1f}MB. Maximum: {MAX_TEXT_SIZE_MB}MB",
                field="file_size",
                value=file_size,
                constraint=f"max_size_{max_size}"
            )
        
        # Check if file is readable
        if not os.access(path, os.R_OK):
            raise ValidationError(
                f"File is not readable: {file_path}",
                field="file_path",
                value=file_path,
                constraint="readable"
            )
        
        # Additional MIME type check
        mime_type, _ = mimetypes.guess_type(file_path)
        if mime_type and not _is_safe_mime_type(mime_type):
            raise ValidationError(
                f"Potentially unsafe file type: {mime_type}",
                field="mime_type",
                value=mime_type,
                constraint="safe_mime_type"
            )
        
        return True
        
    except ValidationError:
        raise
    except Exception as e:
        raise ValidationError(f"Error validating input file: {e}")


def validate_output_path(output_path: str) -> bool:
    """
    Validate that an output path is safe and writable.
    
    Args:
        output_path: Path for the output file
        
    Returns:
        bool: True if path is valid, False otherwise
        
    Raises:
        ValidationError: If path validation fails
    """
    try:
        path = Path(output_path)
        
        # Check path length
        if len(str(path)) > MAX_PATH_LENGTH:
            raise ValidationError(
                f"Path too long: {len(str(path))} characters. Maximum: {MAX_PATH_LENGTH}",
                field="path_length",
                value=len(str(path)),
                constraint=f"max_length_{MAX_PATH_LENGTH}"
            )
        
        # Check filename length
        if len(path.name) > MAX_FILENAME_LENGTH:
            raise ValidationError(
                f"Filename too long: {len(path.name)} characters. Maximum: {MAX_FILENAME_LENGTH}",
                field="filename_length",
                value=len(path.name),
                constraint=f"max_length_{MAX_FILENAME_LENGTH}"
            )
        
        # Check for dangerous path components
        if _has_dangerous_path_components(path):
            raise ValidationError(
                f"Path contains dangerous components: {output_path}",
                field="path_components",
                value=output_path,
                constraint="safe_path_components"
            )
        
        # Check file extension for output
        if not path.suffix.lower() in {'.xlsx', '.xls'}:
            raise ValidationError(
                f"Invalid output file extension: {path.suffix}. Must be .xlsx or .xls",
                field="output_extension",
                value=path.suffix,
                constraint="excel_extension"
            )
        
        # Check if parent directory exists or can be created
        parent_dir = path.parent
        if not parent_dir.exists():
            try:
                parent_dir.mkdir(parents=True, exist_ok=True)
            except Exception as e:
                raise ValidationError(
                    f"Cannot create output directory: {parent_dir}. Error: {e}",
                    field="output_directory",
                    value=str(parent_dir),
                    constraint="writable_directory"
                )
        
        # Check if directory is writable
        if not os.access(parent_dir, os.W_OK):
            raise ValidationError(
                f"Output directory is not writable: {parent_dir}",
                field="directory_permissions",
                value=str(parent_dir),
                constraint="writable"
            )
        
        return True
        
    except ValidationError:
        raise
    except Exception as e:
        raise ValidationError(f"Error validating output path: {e}")


def validate_text_content(text: str, max_size_mb: Optional[float] = None) -> bool:
    """
    Validate and sanitize text content for security and size constraints.
    
    Args:
        text: Text content to validate
        max_size_mb: Maximum size in MB (defaults to global setting)
        
    Returns:
        bool: True if content is valid
        
    Raises:
        ValidationError: If content validation fails
        SecurityError: If security threats are detected
    """
    if not isinstance(text, str):
        raise ValidationError(
            "Content must be a string",
            field="content_type",
            value=type(text).__name__,
            constraint="string_type"
        )
    
    # Check content size
    content_size = len(text.encode('utf-8'))
    max_size = (max_size_mb or MAX_TEXT_SIZE_MB) * 1024 * 1024
    
    if content_size > max_size:
        raise ValidationError(
            f"Content too large: {content_size / (1024*1024):.1f}MB. Maximum: {max_size / (1024*1024):.1f}MB",
            field="content_size",
            value=content_size,
            constraint=f"max_size_{max_size}"
        )
    
    # Check for dangerous patterns
    for pattern in DANGEROUS_REGEX:
        if pattern.search(text):
            raise SecurityError(
                f"Potentially dangerous content detected: {pattern.pattern}",
                security_check="content_scan",
                threat_type="injection_attempt"
            )
    
    # Check for excessive control characters
    control_char_count = sum(1 for c in text if unicodedata.category(c).startswith('C'))
    if control_char_count > len(text) * 0.1:  # More than 10% control characters
        raise SecurityError(
            f"Excessive control characters detected: {control_char_count}/{len(text)}",
            security_check="control_characters",
            threat_type="malformed_content"
        )
    
    return True


def sanitize_filename(filename: str, replacement: str = '_') -> str:
    """
    Sanitize a filename to make it safe for filesystem use.
    
    Args:
        filename: Original filename
        replacement: Character to replace unsafe characters with
        
    Returns:
        str: Sanitized filename
    """
    # Remove or replace dangerous characters
    sanitized = FILENAME_SAFE_REGEX.sub(replacement, filename)
    
    # Remove leading/trailing dots and spaces
    sanitized = sanitized.strip('. ')
    
    # Ensure filename is not empty
    if not sanitized:
        sanitized = "untitled"
    
    # Truncate if too long
    if len(sanitized) > MAX_FILENAME_LENGTH:
        name, ext = os.path.splitext(sanitized)
        max_name_length = MAX_FILENAME_LENGTH - len(ext)
        sanitized = name[:max_name_length] + ext
    
    return sanitized


def sanitize_text_content(text: str) -> str:
    """
    Sanitize text content by removing or escaping dangerous elements.
    
    Args:
        text: Text content to sanitize
        
    Returns:
        str: Sanitized text content
    """
    # Remove dangerous patterns
    sanitized = text
    for pattern in DANGEROUS_REGEX:
        sanitized = pattern.sub('', sanitized)
    
    # Normalize whitespace
    sanitized = WHITESPACE_REGEX.sub(' ', sanitized)
    
    # Remove excessive control characters
    sanitized = ''.join(c for c in sanitized if not unicodedata.category(c).startswith('C') or c in '\n\r\t')
    
    # Normalize Unicode
    sanitized = unicodedata.normalize('NFKC', sanitized)
    
    return sanitized.strip()


def validate_api_key(api_key: str) -> bool:
    """
    Validate API key format and basic security checks.
    
    Args:
        api_key: API key to validate
        
    Returns:
        bool: True if API key appears valid
        
    Raises:
        ValidationError: If API key is invalid
    """
    if not api_key:
        raise ValidationError(
            "API key cannot be empty",
            field="api_key",
            constraint="not_empty"
        )
    
    if not isinstance(api_key, str):
        raise ValidationError(
            "API key must be a string",
            field="api_key",
            value=type(api_key).__name__,
            constraint="string_type"
        )
    
    # Check length (Anthropic keys are typically 64+ characters)
    if len(api_key) < 20:
        raise ValidationError(
            f"API key too short: {len(api_key)} characters. Expected at least 20",
            field="api_key_length",
            value=len(api_key),
            constraint="min_length_20"
        )
    
    # Check for suspicious patterns
    if api_key.lower() in ['test', 'demo', 'example', 'placeholder']:
        raise ValidationError(
            "API key appears to be a placeholder",
            field="api_key",
            value=api_key,
            constraint="not_placeholder"
        )
    
    return True


def validate_configuration_dict(config_dict: Dict[str, Any]) -> Dict[str, List[str]]:
    """
    Validate a configuration dictionary and return validation errors.
    
    Args:
        config_dict: Configuration dictionary to validate
        
    Returns:
        Dict[str, List[str]]: Dictionary of field names to error messages
    """
    errors = {}
    
    # Validate model configuration
    if 'model' in config_dict:
        model_config = config_dict['model']
        if not isinstance(model_config, dict):
            errors['model'] = ['Model configuration must be a dictionary']
        else:
            model_errors = []
            
            # Validate max_tokens
            if 'max_tokens' in model_config:
                max_tokens = model_config['max_tokens']
                if not isinstance(max_tokens, int) or max_tokens <= 0:
                    model_errors.append('max_tokens must be a positive integer')
            
            # Validate temperature
            if 'temperature' in model_config:
                temperature = model_config['temperature']
                if not isinstance(temperature, (int, float)) or not 0 <= temperature <= 2:
                    model_errors.append('temperature must be a number between 0 and 2')
            
            # Validate timeout
            if 'timeout' in model_config:
                timeout = model_config['timeout']
                if not isinstance(timeout, int) or timeout <= 0:
                    model_errors.append('timeout must be a positive integer')
            
            if model_errors:
                errors['model'] = model_errors
    
    # Validate Excel configuration
    if 'excel' in config_dict:
        excel_config = config_dict['excel']
        if not isinstance(excel_config, dict):
            errors['excel'] = ['Excel configuration must be a dictionary']
        else:
            excel_errors = []
            
            # Validate format_level
            if 'format_level' in excel_config:
                format_level = excel_config['format_level']
                if format_level not in ['basic', 'advanced', 'enterprise']:
                    excel_errors.append('format_level must be basic, advanced, or enterprise')
            
            # Validate template_type
            if 'template_type' in excel_config:
                template_type = excel_config['template_type']
                if template_type not in ['auto', 'financial', 'project', 'data', 'report']:
                    excel_errors.append('template_type must be auto, financial, project, data, or report')
            
            if excel_errors:
                errors['excel'] = excel_errors
    
    return errors


def _is_safe_mime_type(mime_type: str) -> bool:
    """
    Check if a MIME type is considered safe for processing.
    
    Args:
        mime_type: MIME type to check
        
    Returns:
        bool: True if MIME type is safe
    """
    safe_types = {
        'text/plain',
        'text/markdown',
        'text/csv',
        'application/json',
        'application/vnd.ms-excel',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    }
    
    return mime_type in safe_types or mime_type.startswith('text/')


def _has_dangerous_path_components(path: Path) -> bool:
    """
    Check if a path contains dangerous components like path traversal.
    
    Args:
        path: Path to check
        
    Returns:
        bool: True if path contains dangerous components
    """
    dangerous_components = {'..', '.', '~'}
    path_parts = set(path.parts)
    
    # Check for path traversal
    if dangerous_components.intersection(path_parts):
        return True
    
    # Check for absolute paths in unexpected places
    if path.is_absolute() and not str(path).startswith(('/tmp', '/var/tmp')):
        # Allow absolute paths only in common temp directories
        return True
    
    # Check for hidden files/directories (starting with .)
    for part in path.parts:
        if part.startswith('.') and part not in {'.', '..'}:
            return True
    
    return False


def create_content_hash(content: str) -> str:
    """
    Create a hash of content for caching and deduplication.
    
    Args:
        content: Content to hash
        
    Returns:
        str: SHA-256 hash of the content
    """
    return hashlib.sha256(content.encode('utf-8')).hexdigest()


def validate_batch_directory(directory_path: str) -> Tuple[bool, List[str]]:
    """
    Validate a directory for batch processing.
    
    Args:
        directory_path: Path to directory to validate
        
    Returns:
        Tuple[bool, List[str]]: (is_valid, list_of_errors)
    """
    errors = []
    
    try:
        path = Path(directory_path)
        
        if not path.exists():
            errors.append(f"Directory does not exist: {directory_path}")
            return False, errors
        
        if not path.is_dir():
            errors.append(f"Path is not a directory: {directory_path}")
            return False, errors
        
        if not os.access(path, os.R_OK):
            errors.append(f"Directory is not readable: {directory_path}")
            return False, errors
        
        # Check for supported files
        supported_files = []
        for ext in ALLOWED_FILE_EXTENSIONS:
            if ext not in {'.xlsx', '.xls'}:  # Exclude output formats
                supported_files.extend(path.glob(f"*{ext}"))
        
        if not supported_files:
            errors.append(f"No supported files found in directory: {directory_path}")
            return False, errors
        
        return True, []
        
    except Exception as e:
        errors.append(f"Error validating directory: {e}")
        return False, errors


# Module-level logger
_logger = logging.getLogger(__name__)