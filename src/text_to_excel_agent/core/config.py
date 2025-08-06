"""
Configuration management for the Text to Excel Agent.

This module handles all configuration settings including API keys, model parameters,
formatting options, and application settings with support for multiple configuration
sources (environment variables, config files, command line arguments).
"""

import os
import yaml
import json
from pathlib import Path
from typing import Dict, Any, Optional, Union
from dataclasses import dataclass, field, asdict
import logging

from ..utils.exceptions import ConfigurationError


@dataclass
class ModelConfig:
    """Configuration for LLM model settings."""
    name: str = "claude-3-5-sonnet-20241022"
    max_tokens: int = 4000
    temperature: float = 0.1
    timeout: int = 60
    max_retries: int = 3
    retry_delay: float = 1.0


@dataclass
class ExcelConfig:
    """Configuration for Excel generation settings."""
    format_level: str = "advanced"  # basic, advanced, enterprise
    template_type: str = "auto"     # auto, financial, project, data, report
    chart_mode: str = "auto"        # none, auto, all
    max_worksheets: int = 0         # 0 = auto-detect
    default_font: str = "Calibri"
    default_font_size: int = 11
    enable_formulas: bool = True
    enable_charts: bool = True
    enable_conditional_formatting: bool = True
    enable_data_validation: bool = True


@dataclass
class CacheConfig:
    """Configuration for caching settings."""
    enabled: bool = True
    cache_dir: str = ".cache"
    max_size_mb: int = 100
    ttl_hours: int = 24
    cleanup_interval_hours: int = 6


@dataclass
class LoggingConfig:
    """Configuration for logging settings."""
    level: str = "INFO"
    format: str = "%(asctime)s - %(name)s - %(levelname)s - %(message)s"
    file_path: Optional[str] = None
    max_file_size_mb: int = 10
    backup_count: int = 5
    enable_console: bool = True


@dataclass
class SecurityConfig:
    """Configuration for security settings."""
    validate_inputs: bool = True
    sanitize_outputs: bool = True
    max_input_size_mb: int = 50
    allowed_file_types: list = field(default_factory=lambda: ['.txt', '.md', '.csv', '.json'])
    enable_api_key_validation: bool = True


class Config:
    """
    Main configuration class that manages all application settings.
    
    This class provides a centralized way to manage configuration from multiple sources:
    - Environment variables
    - Configuration files (YAML/JSON)
    - Command line arguments
    - Default values
    
    Configuration precedence (highest to lowest):
    1. Command line arguments
    2. Configuration file
    3. Environment variables
    4. Default values
    """
    
    def __init__(self, config_file: Optional[str] = None):
        """
        Initialize configuration with default values.
        
        Args:
            config_file: Optional path to configuration file
        """
        # Initialize with default configurations
        self.model = ModelConfig()
        self.excel = ExcelConfig()
        self.cache = CacheConfig()
        self.logging = LoggingConfig()
        self.security = SecurityConfig()
        
        # Application-level settings
        self.anthropic_api_key: Optional[str] = None
        self.verbose: bool = False
        self.debug: bool = False
        self.dry_run: bool = False
        self.output_dir: str = "."
        
        # Load configuration from various sources
        self._load_from_environment()
        
        if config_file:
            self.load_from_file(config_file)
    
    def _load_from_environment(self) -> None:
        """Load configuration from environment variables."""
        # API Key
        self.anthropic_api_key = os.getenv("ANTHROPIC_API_KEY")
        
        # Model settings
        if os.getenv("TEXT_TO_EXCEL_MODEL"):
            self.model.name = os.getenv("TEXT_TO_EXCEL_MODEL")
        if os.getenv("TEXT_TO_EXCEL_MAX_TOKENS"):
            self.model.max_tokens = int(os.getenv("TEXT_TO_EXCEL_MAX_TOKENS"))
        if os.getenv("TEXT_TO_EXCEL_TIMEOUT"):
            self.model.timeout = int(os.getenv("TEXT_TO_EXCEL_TIMEOUT"))
        
        # Excel settings
        if os.getenv("TEXT_TO_EXCEL_FORMAT_LEVEL"):
            self.excel.format_level = os.getenv("TEXT_TO_EXCEL_FORMAT_LEVEL")
        if os.getenv("TEXT_TO_EXCEL_TEMPLATE_TYPE"):
            self.excel.template_type = os.getenv("TEXT_TO_EXCEL_TEMPLATE_TYPE")
        
        # Cache settings
        if os.getenv("TEXT_TO_EXCEL_CACHE_ENABLED"):
            self.cache.enabled = os.getenv("TEXT_TO_EXCEL_CACHE_ENABLED").lower() == "true"
        if os.getenv("TEXT_TO_EXCEL_CACHE_DIR"):
            self.cache.cache_dir = os.getenv("TEXT_TO_EXCEL_CACHE_DIR")
        
        # Logging settings
        if os.getenv("TEXT_TO_EXCEL_LOG_LEVEL"):
            self.logging.level = os.getenv("TEXT_TO_EXCEL_LOG_LEVEL")
        if os.getenv("TEXT_TO_EXCEL_LOG_FILE"):
            self.logging.file_path = os.getenv("TEXT_TO_EXCEL_LOG_FILE")
        
        # Application settings
        if os.getenv("TEXT_TO_EXCEL_VERBOSE"):
            self.verbose = os.getenv("TEXT_TO_EXCEL_VERBOSE").lower() == "true"
        if os.getenv("TEXT_TO_EXCEL_DEBUG"):
            self.debug = os.getenv("TEXT_TO_EXCEL_DEBUG").lower() == "true"
    
    def load_from_file(self, config_file: str) -> None:
        """
        Load configuration from a YAML or JSON file.
        
        Args:
            config_file: Path to configuration file
            
        Raises:
            ConfigurationError: If file cannot be loaded or parsed
        """
        config_path = Path(config_file)
        
        if not config_path.exists():
            raise ConfigurationError(f"Configuration file not found: {config_file}")
        
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                if config_path.suffix.lower() in ['.yaml', '.yml']:
                    config_data = yaml.safe_load(f)
                elif config_path.suffix.lower() == '.json':
                    config_data = json.load(f)
                else:
                    raise ConfigurationError(f"Unsupported configuration file format: {config_path.suffix}")
            
            self._update_from_dict(config_data)
            logging.info(f"Configuration loaded from: {config_file}")
            
        except Exception as e:
            raise ConfigurationError(f"Error loading configuration file {config_file}: {e}")
    
    def save_to_file(self, config_file: str) -> None:
        """
        Save current configuration to a file.
        
        Args:
            config_file: Path to save configuration file
            
        Raises:
            ConfigurationError: If file cannot be saved
        """
        config_path = Path(config_file)
        config_path.parent.mkdir(parents=True, exist_ok=True)
        
        try:
            config_data = self.to_dict()
            
            with open(config_path, 'w', encoding='utf-8') as f:
                if config_path.suffix.lower() in ['.yaml', '.yml']:
                    yaml.dump(config_data, f, default_flow_style=False, indent=2)
                elif config_path.suffix.lower() == '.json':
                    json.dump(config_data, f, indent=2)
                else:
                    raise ConfigurationError(f"Unsupported configuration file format: {config_path.suffix}")
            
            logging.info(f"Configuration saved to: {config_file}")
            
        except Exception as e:
            raise ConfigurationError(f"Error saving configuration file {config_file}: {e}")
    
    def _update_from_dict(self, config_data: Dict[str, Any]) -> None:
        """
        Update configuration from a dictionary.
        
        Args:
            config_data: Configuration data dictionary
        """
        # Update model configuration
        if "model" in config_data:
            model_data = config_data["model"]
            for key, value in model_data.items():
                if hasattr(self.model, key):
                    setattr(self.model, key, value)
        
        # Update Excel configuration
        if "excel" in config_data:
            excel_data = config_data["excel"]
            for key, value in excel_data.items():
                if hasattr(self.excel, key):
                    setattr(self.excel, key, value)
        
        # Update cache configuration
        if "cache" in config_data:
            cache_data = config_data["cache"]
            for key, value in cache_data.items():
                if hasattr(self.cache, key):
                    setattr(self.cache, key, value)
        
        # Update logging configuration
        if "logging" in config_data:
            logging_data = config_data["logging"]
            for key, value in logging_data.items():
                if hasattr(self.logging, key):
                    setattr(self.logging, key, value)
        
        # Update security configuration
        if "security" in config_data:
            security_data = config_data["security"]
            for key, value in security_data.items():
                if hasattr(self.security, key):
                    setattr(self.security, key, value)
        
        # Update application-level settings
        app_settings = ["anthropic_api_key", "verbose", "debug", "dry_run", "output_dir"]
        for setting in app_settings:
            if setting in config_data:
                setattr(self, setting, config_data[setting])
    
    def update(self, config_dict: Dict[str, Any]) -> None:
        """
        Update configuration with values from a dictionary.
        
        Args:
            config_dict: Dictionary with configuration updates
        """
        self._update_from_dict(config_dict)
    
    def to_dict(self) -> Dict[str, Any]:
        """
        Convert configuration to a dictionary.
        
        Returns:
            Dict[str, Any]: Configuration as dictionary
        """
        return {
            "model": asdict(self.model),
            "excel": asdict(self.excel),
            "cache": asdict(self.cache),
            "logging": asdict(self.logging),
            "security": asdict(self.security),
            "anthropic_api_key": self.anthropic_api_key,
            "verbose": self.verbose,
            "debug": self.debug,
            "dry_run": self.dry_run,
            "output_dir": self.output_dir
        }
    
    def validate(self) -> None:
        """
        Validate configuration settings.
        
        Raises:
            ConfigurationError: If configuration is invalid
        """
        # Validate API key
        if not self.anthropic_api_key:
            raise ConfigurationError(
                "Anthropic API key is required. Set ANTHROPIC_API_KEY environment variable "
                "or provide --api-key argument."
            )
        
        # Validate model settings
        if self.model.max_tokens <= 0:
            raise ConfigurationError("max_tokens must be positive")
        
        if self.model.timeout <= 0:
            raise ConfigurationError("timeout must be positive")
        
        if not 0 <= self.model.temperature <= 2:
            raise ConfigurationError("temperature must be between 0 and 2")
        
        # Validate Excel settings
        valid_format_levels = ["basic", "advanced", "enterprise"]
        if self.excel.format_level not in valid_format_levels:
            raise ConfigurationError(f"format_level must be one of: {valid_format_levels}")
        
        valid_template_types = ["auto", "financial", "project", "data", "report"]
        if self.excel.template_type not in valid_template_types:
            raise ConfigurationError(f"template_type must be one of: {valid_template_types}")
        
        valid_chart_modes = ["none", "auto", "all"]
        if self.excel.chart_mode not in valid_chart_modes:
            raise ConfigurationError(f"chart_mode must be one of: {valid_chart_modes}")
        
        # Validate cache settings
        if self.cache.max_size_mb <= 0:
            raise ConfigurationError("cache max_size_mb must be positive")
        
        if self.cache.ttl_hours <= 0:
            raise ConfigurationError("cache ttl_hours must be positive")
        
        # Validate security settings
        if self.security.max_input_size_mb <= 0:
            raise ConfigurationError("max_input_size_mb must be positive")
        
        logging.info("Configuration validation passed")
    
    def get_cache_dir(self) -> Path:
        """
        Get the cache directory path, creating it if necessary.
        
        Returns:
            Path: Cache directory path
        """
        cache_path = Path(self.cache.cache_dir)
        cache_path.mkdir(parents=True, exist_ok=True)
        return cache_path
    
    def __str__(self) -> str:
        """String representation of configuration (without sensitive data)."""
        config_dict = self.to_dict()
        # Remove sensitive information
        if config_dict.get("anthropic_api_key"):
            config_dict["anthropic_api_key"] = "***REDACTED***"
        
        return f"Config({config_dict})"
    
    def __repr__(self) -> str:
        """Detailed representation of configuration."""
        return self.__str__()


def load_default_config() -> Config:
    """
    Load default configuration with environment variable overrides.
    
    Returns:
        Config: Default configuration instance
    """
    return Config()


def create_sample_config_file(output_path: str) -> None:
    """
    Create a sample configuration file with all available options.
    
    Args:
        output_path: Path where to save the sample configuration
    """
    sample_config = {
        "model": {
            "name": "claude-3-5-sonnet-20241022",
            "max_tokens": 4000,
            "temperature": 0.1,
            "timeout": 60,
            "max_retries": 3,
            "retry_delay": 1.0
        },
        "excel": {
            "format_level": "advanced",
            "template_type": "auto",
            "chart_mode": "auto",
            "max_worksheets": 0,
            "default_font": "Calibri",
            "default_font_size": 11,
            "enable_formulas": True,
            "enable_charts": True,
            "enable_conditional_formatting": True,
            "enable_data_validation": True
        },
        "cache": {
            "enabled": True,
            "cache_dir": ".cache",
            "max_size_mb": 100,
            "ttl_hours": 24,
            "cleanup_interval_hours": 6
        },
        "logging": {
            "level": "INFO",
            "format": "%(asctime)s - %(name)s - %(levelname)s - %(message)s",
            "file_path": None,
            "max_file_size_mb": 10,
            "backup_count": 5,
            "enable_console": True
        },
        "security": {
            "validate_inputs": True,
            "sanitize_outputs": True,
            "max_input_size_mb": 50,
            "allowed_file_types": [".txt", ".md", ".csv", ".json"],
            "enable_api_key_validation": True
        },
        "anthropic_api_key": "your-api-key-here",
        "verbose": False,
        "debug": False,
        "dry_run": False,
        "output_dir": "."
    }
    
    config_path = Path(output_path)
    config_path.parent.mkdir(parents=True, exist_ok=True)
    
    with open(config_path, 'w', encoding='utf-8') as f:
        if config_path.suffix.lower() in ['.yaml', '.yml']:
            yaml.dump(sample_config, f, default_flow_style=False, indent=2)
        else:
            json.dump(sample_config, f, indent=2)
    
    print(f"Sample configuration saved to: {output_path}")