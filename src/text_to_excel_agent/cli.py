#!/usr/bin/env python3
"""
Command Line Interface for Text to Excel Agent

This module provides a comprehensive CLI interface for converting text to Excel files
with intelligent structure detection and advanced Excel features.
"""

import argparse
import sys
import os
import logging
from pathlib import Path
from typing import Optional, List, Dict, Any
import json

from .core.agent import TextToExcelAgent
from .core.config import Config
from .utils.logger import setup_logging
from .utils.validators import validate_input_file, validate_output_path
from .utils.exceptions import TextToExcelError, ConfigurationError


def create_parser() -> argparse.ArgumentParser:
    """
    Create and configure the argument parser for the CLI.
    
    Returns:
        argparse.ArgumentParser: Configured argument parser
    """
    parser = argparse.ArgumentParser(
        prog="text-to-excel",
        description="Enterprise text-to-excel conversion agent with intelligent structure detection",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Convert text directly
  text-to-excel "Sales Q1: $100k, Q2: $150k" -o sales.xlsx
  
  # Convert from file
  text-to-excel -i data.md -o report.xlsx --format advanced
  
  # Use custom template
  text-to-excel -i data.txt -o output.xlsx --template financial --charts auto
  
  # Batch processing
  text-to-excel --batch input_folder/ --output-dir results/
  
  # Custom configuration
  text-to-excel -i data.md -o report.xlsx --config config.yaml --verbose
        """
    )
    
    # Input options
    input_group = parser.add_mutually_exclusive_group(required=True)
    input_group.add_argument(
        "text",
        nargs="?",
        help="Text content to convert to Excel (use quotes for multi-word text)"
    )
    input_group.add_argument(
        "-i", "--input",
        type=str,
        help="Path to input file (supports .txt, .md, .csv, .json)"
    )
    input_group.add_argument(
        "--batch",
        type=str,
        help="Directory path for batch processing multiple files"
    )
    
    # Output options
    parser.add_argument(
        "-o", "--output",
        type=str,
        help="Output Excel file path (default: output.xlsx)"
    )
    parser.add_argument(
        "--output-dir",
        type=str,
        help="Output directory for batch processing (default: current directory)"
    )
    
    # Processing options
    parser.add_argument(
        "--format",
        choices=["basic", "advanced", "enterprise"],
        default="advanced",
        help="Excel formatting level (default: advanced)"
    )
    parser.add_argument(
        "--template",
        choices=["auto", "financial", "project", "data", "report"],
        default="auto",
        help="Excel template type (default: auto-detect)"
    )
    parser.add_argument(
        "--charts",
        choices=["none", "auto", "all"],
        default="auto",
        help="Chart generation mode (default: auto)"
    )
    parser.add_argument(
        "--worksheets",
        type=int,
        default=0,
        help="Maximum number of worksheets (0 = auto-detect, default: 0)"
    )
    
    # Model and API options
    parser.add_argument(
        "--model",
        choices=["claude-3-5-sonnet-20241022", "claude-3-haiku-20240307"],
        default="claude-3-5-sonnet-20241022",
        help="Anthropic model to use (default: claude-3-5-sonnet-20241022)"
    )
    parser.add_argument(
        "--api-key",
        type=str,
        help="Anthropic API key (overrides environment variable)"
    )
    parser.add_argument(
        "--max-tokens",
        type=int,
        default=4000,
        help="Maximum tokens for LLM requests (default: 4000)"
    )
    
    # Configuration options
    parser.add_argument(
        "--config",
        type=str,
        help="Path to configuration file (YAML or JSON)"
    )
    parser.add_argument(
        "--save-config",
        type=str,
        help="Save current configuration to file"
    )
    
    # Logging and debugging
    parser.add_argument(
        "-v", "--verbose",
        action="store_true",
        help="Enable verbose logging"
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Enable debug logging"
    )
    parser.add_argument(
        "--log-file",
        type=str,
        help="Log file path (default: logs to console)"
    )
    
    # Performance options
    parser.add_argument(
        "--cache",
        action="store_true",
        default=True,
        help="Enable response caching (default: enabled)"
    )
    parser.add_argument(
        "--no-cache",
        action="store_true",
        help="Disable response caching"
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=60,
        help="API request timeout in seconds (default: 60)"
    )
    
    # Utility options
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {get_version()}"
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Show what would be done without actually creating files"
    )
    
    return parser


def get_version() -> str:
    """Get the current version of the application."""
    try:
        from . import __version__
        return __version__
    except ImportError:
        return "unknown"


def validate_arguments(args: argparse.Namespace) -> None:
    """
    Validate command line arguments and raise errors for invalid combinations.
    
    Args:
        args: Parsed command line arguments
        
    Raises:
        ConfigurationError: If arguments are invalid or incompatible
    """
    # Validate input file if provided
    if args.input and not validate_input_file(args.input):
        raise ConfigurationError(f"Invalid input file: {args.input}")
    
    # Validate batch directory
    if args.batch:
        if not os.path.isdir(args.batch):
            raise ConfigurationError(f"Batch directory does not exist: {args.batch}")
        if not args.output_dir:
            args.output_dir = "."
    
    # Validate output path
    if args.output:
        if not validate_output_path(args.output):
            raise ConfigurationError(f"Invalid output path: {args.output}")
    elif not args.batch:
        args.output = "output.xlsx"
    
    # Validate configuration file
    if args.config and not os.path.isfile(args.config):
        raise ConfigurationError(f"Configuration file does not exist: {args.config}")
    
    # Handle cache options
    if args.no_cache:
        args.cache = False


def setup_configuration(args: argparse.Namespace) -> Config:
    """
    Set up configuration from arguments and config files.
    
    Args:
        args: Parsed command line arguments
        
    Returns:
        Config: Configured application settings
    """
    config = Config()
    
    # Load from config file if provided
    if args.config:
        config.load_from_file(args.config)
    
    # Override with command line arguments
    config_dict = {
        "model": args.model,
        "max_tokens": args.max_tokens,
        "timeout": args.timeout,
        "cache_enabled": args.cache,
        "format_level": args.format,
        "template_type": args.template,
        "chart_mode": args.charts,
        "max_worksheets": args.worksheets,
        "verbose": args.verbose,
        "debug": args.debug,
        "dry_run": args.dry_run
    }
    
    # Set API key if provided
    if args.api_key:
        config_dict["anthropic_api_key"] = args.api_key
    
    config.update(config_dict)
    
    # Save configuration if requested
    if args.save_config:
        config.save_to_file(args.save_config)
    
    return config


def process_single_file(agent: TextToExcelAgent, input_text: str, 
                       output_path: str, args: argparse.Namespace) -> bool:
    """
    Process a single text input and generate Excel file.
    
    Args:
        agent: TextToExcelAgent instance
        input_text: Text content to process
        output_path: Output Excel file path
        args: Command line arguments
        
    Returns:
        bool: True if successful, False otherwise
    """
    try:
        if args.dry_run:
            logging.info(f"[DRY RUN] Would process text and create: {output_path}")
            return True
        
        logging.info(f"Processing text content...")
        result = agent.convert_text_to_excel(
            text=input_text,
            output_path=output_path,
            template_type=args.template,
            format_level=args.format,
            chart_mode=args.charts,
            max_worksheets=args.worksheets
        )
        
        if result.success:
            logging.info(f"Successfully created Excel file: {output_path}")
            if args.verbose:
                logging.info(f"Worksheets created: {result.worksheet_count}")
                logging.info(f"Charts generated: {result.chart_count}")
                logging.info(f"Processing time: {result.processing_time:.2f}s")
            return True
        else:
            logging.error(f"Failed to create Excel file: {result.error}")
            return False
            
    except Exception as e:
        logging.error(f"Error processing file: {e}")
        return False


def process_batch(agent: TextToExcelAgent, batch_dir: str, 
                 output_dir: str, args: argparse.Namespace) -> Dict[str, bool]:
    """
    Process multiple files in batch mode.
    
    Args:
        agent: TextToExcelAgent instance
        batch_dir: Directory containing input files
        output_dir: Directory for output files
        args: Command line arguments
        
    Returns:
        Dict[str, bool]: Results for each processed file
    """
    results = {}
    batch_path = Path(batch_dir)
    output_path = Path(output_dir)
    
    # Create output directory if it doesn't exist
    output_path.mkdir(parents=True, exist_ok=True)
    
    # Supported file extensions
    supported_extensions = {'.txt', '.md', '.csv', '.json'}
    
    # Find all supported files
    input_files = []
    for ext in supported_extensions:
        input_files.extend(batch_path.glob(f"*{ext}"))
    
    if not input_files:
        logging.warning(f"No supported files found in {batch_dir}")
        return results
    
    logging.info(f"Found {len(input_files)} files to process")
    
    for input_file in input_files:
        try:
            # Read input file
            with open(input_file, 'r', encoding='utf-8') as f:
                content = f.read()
            
            # Generate output filename
            output_file = output_path / f"{input_file.stem}.xlsx"
            
            # Process file
            success = process_single_file(agent, content, str(output_file), args)
            results[str(input_file)] = success
            
        except Exception as e:
            logging.error(f"Error processing {input_file}: {e}")
            results[str(input_file)] = False
    
    return results


def main() -> int:
    """
    Main entry point for the CLI application.
    
    Returns:
        int: Exit code (0 for success, 1 for error)
    """
    try:
        # Parse arguments
        parser = create_parser()
        args = parser.parse_args()
        
        # Validate arguments
        validate_arguments(args)
        
        # Setup logging
        log_level = logging.DEBUG if args.debug else (logging.INFO if args.verbose else logging.WARNING)
        setup_logging(level=log_level, log_file=args.log_file)
        
        # Setup configuration
        config = setup_configuration(args)
        
        # Initialize agent
        agent = TextToExcelAgent(config)
        
        # Process input
        if args.batch:
            # Batch processing
            results = process_batch(agent, args.batch, args.output_dir, args)
            
            # Report results
            successful = sum(1 for success in results.values() if success)
            total = len(results)
            
            logging.info(f"Batch processing complete: {successful}/{total} files successful")
            
            if args.verbose:
                for file_path, success in results.items():
                    status = "✓" if success else "✗"
                    logging.info(f"  {status} {file_path}")
            
            return 0 if successful == total else 1
            
        else:
            # Single file processing
            if args.input:
                # Read from file
                with open(args.input, 'r', encoding='utf-8') as f:
                    input_text = f.read()
            else:
                # Use direct text input
                input_text = args.text
            
            success = process_single_file(agent, input_text, args.output, args)
            return 0 if success else 1
            
    except KeyboardInterrupt:
        logging.info("Operation cancelled by user")
        return 1
        
    except ConfigurationError as e:
        logging.error(f"Configuration error: {e}")
        return 1
        
    except TextToExcelError as e:
        logging.error(f"Application error: {e}")
        return 1
        
    except Exception as e:
        logging.error(f"Unexpected error: {e}")
        if args.debug if 'args' in locals() else False:
            import traceback
            logging.debug(traceback.format_exc())
        return 1


if __name__ == "__main__":
    sys.exit(main())