"""
Text to Excel Agent

An enterprise-level CLI tool that converts unstructured text into sophisticated Excel files
using intelligent content analysis powered by Anthropic Claude.

Author: AI Agent
Version: 1.0.0
License: MIT
"""

__version__ = "1.0.0"
__author__ = "AI Agent"
__email__ = "agent@example.com"
__description__ = "Enterprise text-to-excel conversion agent with intelligent structure detection"

from .core.agent import TextToExcelAgent
from .core.config import Config
from .cli import main

__all__ = [
    "TextToExcelAgent",
    "Config", 
    "main",
    "__version__",
    "__author__",
    "__description__"
]