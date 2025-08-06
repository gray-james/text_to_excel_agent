"""
Custom exceptions for the Text to Excel Agent.

This module defines all custom exception classes used throughout the application
to provide clear error handling and debugging information.
"""

from typing import Optional, Any, Dict


class TextToExcelError(Exception):
    """
    Base exception class for all Text to Excel Agent errors.
    
    This is the parent class for all custom exceptions in the application,
    providing common functionality for error handling and logging.
    """
    
    def __init__(self, message: str, error_code: Optional[str] = None, 
                 details: Optional[Dict[str, Any]] = None):
        """
        Initialize the exception.
        
        Args:
            message: Human-readable error message
            error_code: Optional error code for programmatic handling
            details: Optional dictionary with additional error details
        """
        super().__init__(message)
        self.message = message
        self.error_code = error_code
        self.details = details or {}
    
    def __str__(self) -> str:
        """Return string representation of the error."""
        if self.error_code:
            return f"[{self.error_code}] {self.message}"
        return self.message
    
    def to_dict(self) -> Dict[str, Any]:
        """
        Convert exception to dictionary for logging or serialization.
        
        Returns:
            Dict[str, Any]: Exception data as dictionary
        """
        return {
            "error_type": self.__class__.__name__,
            "message": self.message,
            "error_code": self.error_code,
            "details": self.details
        }


class ConfigurationError(TextToExcelError):
    """
    Exception raised for configuration-related errors.
    
    This includes invalid configuration files, missing required settings,
    invalid parameter values, and environment setup issues.
    """
    
    def __init__(self, message: str, config_key: Optional[str] = None, 
                 config_value: Optional[Any] = None):
        """
        Initialize configuration error.
        
        Args:
            message: Error message
            config_key: The configuration key that caused the error
            config_value: The invalid configuration value
        """
        details = {}
        if config_key:
            details["config_key"] = config_key
        if config_value is not None:
            details["config_value"] = str(config_value)
        
        super().__init__(message, "CONFIG_ERROR", details)
        self.config_key = config_key
        self.config_value = config_value


class ValidationError(TextToExcelError):
    """
    Exception raised for input validation errors.
    
    This includes invalid file formats, malformed input data,
    security violations, and constraint violations.
    """
    
    def __init__(self, message: str, field: Optional[str] = None, 
                 value: Optional[Any] = None, constraint: Optional[str] = None):
        """
        Initialize validation error.
        
        Args:
            message: Error message
            field: The field that failed validation
            value: The invalid value
            constraint: The constraint that was violated
        """
        details = {}
        if field:
            details["field"] = field
        if value is not None:
            details["value"] = str(value)
        if constraint:
            details["constraint"] = constraint
        
        super().__init__(message, "VALIDATION_ERROR", details)
        self.field = field
        self.value = value
        self.constraint = constraint


class LLMError(TextToExcelError):
    """
    Exception raised for LLM-related errors.
    
    This includes API errors, authentication failures, rate limiting,
    model errors, and response parsing issues.
    """
    
    def __init__(self, message: str, api_error: Optional[str] = None,
                 status_code: Optional[int] = None, retry_after: Optional[int] = None):
        """
        Initialize LLM error.
        
        Args:
            message: Error message
            api_error: Original API error message
            status_code: HTTP status code if applicable
            retry_after: Seconds to wait before retrying
        """
        details = {}
        if api_error:
            details["api_error"] = api_error
        if status_code:
            details["status_code"] = status_code
        if retry_after:
            details["retry_after"] = retry_after
        
        super().__init__(message, "LLM_ERROR", details)
        self.api_error = api_error
        self.status_code = status_code
        self.retry_after = retry_after


class ExcelGenerationError(TextToExcelError):
    """
    Exception raised for Excel generation errors.
    
    This includes file I/O errors, formatting errors, formula errors,
    chart generation issues, and workbook creation problems.
    """
    
    def __init__(self, message: str, operation: Optional[str] = None,
                 worksheet: Optional[str] = None, cell_reference: Optional[str] = None):
        """
        Initialize Excel generation error.
        
        Args:
            message: Error message
            operation: The Excel operation that failed
            worksheet: The worksheet where the error occurred
            cell_reference: The cell reference where the error occurred
        """
        details = {}
        if operation:
            details["operation"] = operation
        if worksheet:
            details["worksheet"] = worksheet
        if cell_reference:
            details["cell_reference"] = cell_reference
        
        super().__init__(message, "EXCEL_ERROR", details)
        self.operation = operation
        self.worksheet = worksheet
        self.cell_reference = cell_reference


class CacheError(TextToExcelError):
    """
    Exception raised for cache-related errors.
    
    This includes cache corruption, storage issues, serialization errors,
    and cache cleanup problems.
    """
    
    def __init__(self, message: str, cache_key: Optional[str] = None,
                 cache_operation: Optional[str] = None):
        """
        Initialize cache error.
        
        Args:
            message: Error message
            cache_key: The cache key involved in the error
            cache_operation: The cache operation that failed
        """
        details = {}
        if cache_key:
            details["cache_key"] = cache_key
        if cache_operation:
            details["cache_operation"] = cache_operation
        
        super().__init__(message, "CACHE_ERROR", details)
        self.cache_key = cache_key
        self.cache_operation = cache_operation


class SecurityError(TextToExcelError):
    """
    Exception raised for security-related errors.
    
    This includes input sanitization failures, file access violations,
    API key validation errors, and other security concerns.
    """
    
    def __init__(self, message: str, security_check: Optional[str] = None,
                 threat_type: Optional[str] = None):
        """
        Initialize security error.
        
        Args:
            message: Error message
            security_check: The security check that failed
            threat_type: The type of security threat detected
        """
        details = {}
        if security_check:
            details["security_check"] = security_check
        if threat_type:
            details["threat_type"] = threat_type
        
        super().__init__(message, "SECURITY_ERROR", details)
        self.security_check = security_check
        self.threat_type = threat_type


class ResourceError(TextToExcelError):
    """
    Exception raised for resource-related errors.
    
    This includes memory limitations, disk space issues, timeout errors,
    and other resource constraints.
    """
    
    def __init__(self, message: str, resource_type: Optional[str] = None,
                 limit_exceeded: Optional[str] = None):
        """
        Initialize resource error.
        
        Args:
            message: Error message
            resource_type: The type of resource that caused the error
            limit_exceeded: The specific limit that was exceeded
        """
        details = {}
        if resource_type:
            details["resource_type"] = resource_type
        if limit_exceeded:
            details["limit_exceeded"] = limit_exceeded
        
        super().__init__(message, "RESOURCE_ERROR", details)
        self.resource_type = resource_type
        self.limit_exceeded = limit_exceeded


# Exception mapping for easier error handling
EXCEPTION_MAP = {
    "config": ConfigurationError,
    "validation": ValidationError,
    "llm": LLMError,
    "excel": ExcelGenerationError,
    "cache": CacheError,
    "security": SecurityError,
    "resource": ResourceError
}


def create_exception(error_type: str, message: str, **kwargs) -> TextToExcelError:
    """
    Factory function to create appropriate exception based on error type.
    
    Args:
        error_type: Type of error (config, validation, llm, excel, etc.)
        message: Error message
        **kwargs: Additional arguments for specific exception types
        
    Returns:
        TextToExcelError: Appropriate exception instance
    """
    exception_class = EXCEPTION_MAP.get(error_type, TextToExcelError)
    return exception_class(message, **kwargs)


def handle_exception(func):
    """
    Decorator to handle exceptions and convert them to appropriate types.
    
    This decorator can be used to wrap functions and automatically
    convert generic exceptions to more specific TextToExcelError types.
    """
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except TextToExcelError:
            # Re-raise our custom exceptions as-is
            raise
        except Exception as e:
            # Convert generic exceptions to TextToExcelError
            raise TextToExcelError(f"Unexpected error in {func.__name__}: {str(e)}")
    
    return wrapper