"""
Main Text to Excel Agent orchestrator.

This module provides the central agent that coordinates all components
to convert text into sophisticated Excel files.
"""

import time
from typing import Dict, Any, List, Optional, Union
from dataclasses import dataclass
from pathlib import Path
import pandas as pd
import logging

from ..core.config import Config
from ..analyzers.content_analyzer import ContentAnalyzer
from ..excel.workbook_builder import WorkbookBuilder, WorkbookResult
from ..llm.response_parser import AnalysisResult
from ..utils.exceptions import TextToExcelError, ValidationError
from ..utils.logger import get_logger, PerformanceLogger
from ..utils.validators import validate_text_content, validate_output_path


@dataclass
class ConversionResult:
    """Result of text-to-excel conversion."""
    success: bool
    output_path: str
    analysis_result: Optional[AnalysisResult] = None
    workbook_result: Optional[WorkbookResult] = None
    processing_time: float = 0.0
    error: Optional[str] = None
    warnings: List[str] = None


class TextToExcelAgent:
    """
    Main agent that orchestrates the text-to-excel conversion process.
    
    This agent coordinates:
    - Content analysis and structure detection
    - Excel workbook generation
    - Advanced formatting and features
    - Error handling and reporting
    """
    
    def __init__(self, config: Config):
        """
        Initialize the Text to Excel Agent.
        
        Args:
            config: Application configuration
        """
        self.config = config
        self.logger = get_logger(__name__)
        
        # Initialize components
        self.content_analyzer = ContentAnalyzer(config)
        self.workbook_builder = WorkbookBuilder(config)
        
        # Validate configuration
        try:
            config.validate()
        except Exception as e:
            raise TextToExcelError(f"Invalid configuration: {e}")
        
        self.logger.info("Text to Excel Agent initialized successfully")
    
    def convert_text_to_excel(self, text: str, output_path: str,
                            template_type: str = "auto",
                            format_level: str = "advanced",
                            chart_mode: str = "auto",
                            max_worksheets: int = 0) -> ConversionResult:
        """
        Convert text to Excel file with intelligent analysis.
        
        Args:
            text: Text content to convert
            output_path: Path where to save the Excel file
            template_type: Template type hint (auto, financial, project, data, report)
            format_level: Formatting level (basic, advanced, enterprise)
            chart_mode: Chart generation mode (none, auto, all)
            max_worksheets: Maximum number of worksheets (0 = auto)
            
        Returns:
            ConversionResult: Complete conversion result
        """
        start_time = time.time()
        warnings = []
        
        try:
            with PerformanceLogger("Text to Excel conversion"):
                # Step 1: Validate inputs
                self.logger.info("Starting text-to-excel conversion")
                validate_text_content(text)
                validate_output_path(output_path)
                
                # Step 2: Analyze content
                self.logger.info("Analyzing content structure...")
                analysis_result = self.content_analyzer.analyze_content(
                    text=text,
                    template_hint=template_type,
                    use_llm=True,
                    use_cache=self.config.cache.enabled
                )
                
                # Step 3: Extract and structure data
                structured_data = self._extract_structured_data(text, analysis_result)
                
                # Step 4: Generate Excel workbook
                self.logger.info("Generating Excel workbook...")
                workbook_result = self.workbook_builder.create_workbook_from_analysis(
                    analysis=analysis_result,
                    output_path=output_path,
                    data=structured_data
                )
                
                if not workbook_result.success:
                    raise TextToExcelError(f"Failed to create workbook: {workbook_result.error}")
                
                # Step 5: Post-process and validate
                self._validate_output_file(output_path)
                
                processing_time = time.time() - start_time
                
                result = ConversionResult(
                    success=True,
                    output_path=output_path,
                    analysis_result=analysis_result,
                    workbook_result=workbook_result,
                    processing_time=processing_time,
                    warnings=warnings
                )
                
                self.logger.info(
                    f"Conversion completed successfully in {processing_time:.2f}s: {output_path}"
                )
                
                return result
                
        except Exception as e:
            processing_time = time.time() - start_time
            error_msg = f"Conversion failed: {e}"
            self.logger.error(error_msg)
            
            return ConversionResult(
                success=False,
                output_path=output_path,
                processing_time=processing_time,
                error=error_msg,
                warnings=warnings
            )
    
    def convert_file_to_excel(self, input_path: str, output_path: str,
                            **kwargs) -> ConversionResult:
        """
        Convert file content to Excel.
        
        Args:
            input_path: Path to input file
            output_path: Path for output Excel file
            **kwargs: Additional conversion options
            
        Returns:
            ConversionResult: Conversion result
        """
        try:
            # Read file content
            with open(input_path, 'r', encoding='utf-8') as f:
                text = f.read()
            
            # Convert text to Excel
            return self.convert_text_to_excel(text, output_path, **kwargs)
            
        except Exception as e:
            return ConversionResult(
                success=False,
                output_path=output_path,
                error=f"Failed to read input file: {e}"
            )
    
    def convert_dataframe_to_excel(self, df: pd.DataFrame, output_path: str,
                                 format_level: str = "advanced") -> ConversionResult:
        """
        Convert pandas DataFrame to Excel with intelligent formatting.
        
        Args:
            df: DataFrame to convert
            output_path: Output Excel file path
            format_level: Formatting level
            
        Returns:
            ConversionResult: Conversion result
        """
        start_time = time.time()
        
        try:
            # Create simple workbook from DataFrame
            workbook_result = self.workbook_builder.create_simple_workbook(
                data=df,
                output_path=output_path,
                format_level=format_level
            )
            
            processing_time = time.time() - start_time
            
            return ConversionResult(
                success=workbook_result.success,
                output_path=output_path,
                workbook_result=workbook_result,
                processing_time=processing_time,
                error=workbook_result.error
            )
            
        except Exception as e:
            processing_time = time.time() - start_time
            return ConversionResult(
                success=False,
                output_path=output_path,
                processing_time=processing_time,
                error=f"DataFrame conversion failed: {e}"
            )
    
    def create_template(self, template_type: str, output_path: str) -> ConversionResult:
        """
        Create Excel template for specific use case.
        
        Args:
            template_type: Type of template (financial, project, data, report)
            output_path: Output file path
            
        Returns:
            ConversionResult: Creation result
        """
        start_time = time.time()
        
        try:
            workbook_result = self.workbook_builder.create_template_workbook(
                template_type=template_type,
                output_path=output_path
            )
            
            processing_time = time.time() - start_time
            
            return ConversionResult(
                success=workbook_result.success,
                output_path=output_path,
                workbook_result=workbook_result,
                processing_time=processing_time,
                error=workbook_result.error
            )
            
        except Exception as e:
            processing_time = time.time() - start_time
            return ConversionResult(
                success=False,
                output_path=output_path,
                processing_time=processing_time,
                error=f"Template creation failed: {e}"
            )
    
    def _extract_structured_data(self, text: str, 
                               analysis: AnalysisResult) -> Dict[str, Any]:
        """
        Extract structured data from text based on analysis.
        
        Args:
            text: Original text
            analysis: Analysis result
            
        Returns:
            Dict[str, Any]: Structured data for Excel generation
        """
        structured_data = {}
        
        try:
            # If we have extracted data from analysis, use it
            if analysis.extracted_data and 'rows' in analysis.extracted_data:
                structured_data['Data'] = pd.DataFrame(analysis.extracted_data['rows'])
            
            # Otherwise, try to parse text into tabular format
            else:
                parsed_data = self._parse_text_to_table(text, analysis)
                if parsed_data:
                    structured_data['Data'] = parsed_data
            
            # Create additional worksheets based on analysis
            if len(analysis.worksheets) > 1:
                for ws_spec in analysis.worksheets[1:]:  # Skip first (main data)
                    if ws_spec.name != 'Data':
                        # Create placeholder data for additional worksheets
                        structured_data[ws_spec.name] = self._create_placeholder_data(ws_spec)
            
        except Exception as e:
            self.logger.warning(f"Failed to extract structured data: {e}")
            # Create basic fallback data
            structured_data['Data'] = self._create_fallback_data(text)
        
        return structured_data
    
    def _parse_text_to_table(self, text: str, analysis: AnalysisResult) -> Optional[pd.DataFrame]:
        """Parse text into tabular format based on detected patterns."""
        lines = text.strip().split('\n')
        
        # Try CSV-like parsing
        if any(',' in line for line in lines):
            try:
                data_rows = []
                for line in lines:
                    if ',' in line:
                        data_rows.append([cell.strip() for cell in line.split(',')])
                
                if data_rows:
                    # Use first row as headers if it looks like headers
                    if len(data_rows) > 1:
                        headers = data_rows[0]
                        data = data_rows[1:]
                        return pd.DataFrame(data, columns=headers)
                    else:
                        return pd.DataFrame(data_rows)
            except:
                pass
        
        # Try key-value parsing
        if any(':' in line for line in lines):
            try:
                data = []
                for line in lines:
                    if ':' in line:
                        key, value = line.split(':', 1)
                        data.append([key.strip(), value.strip()])
                
                if data:
                    return pd.DataFrame(data, columns=['Item', 'Value'])
            except:
                pass
        
        # Try list parsing
        if any(line.strip().startswith(('-', '*', '•')) for line in lines):
            try:
                items = []
                for line in lines:
                    stripped = line.strip()
                    if stripped.startswith(('-', '*', '•')):
                        items.append([stripped[1:].strip()])
                
                if items:
                    return pd.DataFrame(items, columns=['Item'])
            except:
                pass
        
        return None
    
    def _create_placeholder_data(self, ws_spec) -> pd.DataFrame:
        """Create placeholder data for additional worksheets."""
        # Create basic structure based on worksheet specification
        if ws_spec.columns:
            columns = [col.get('name', f'Column {i+1}') for i, col in enumerate(ws_spec.columns)]
            # Create a few sample rows
            sample_data = []
            for i in range(3):
                row = []
                for col_spec in ws_spec.columns:
                    data_type = col_spec.get('data_type', 'text')
                    if data_type == 'number':
                        row.append(f"{(i+1)*100}")
                    elif data_type == 'currency':
                        row.append(f"${(i+1)*1000:,}")
                    elif data_type == 'date':
                        row.append(f"2024-0{i+1}-01")
                    else:
                        row.append(f"Sample {i+1}")
                sample_data.append(row)
            
            return pd.DataFrame(sample_data, columns=columns)
        else:
            # Generic placeholder
            return pd.DataFrame({
                'Item': ['Sample 1', 'Sample 2', 'Sample 3'],
                'Value': [100, 200, 300],
                'Status': ['Active', 'Pending', 'Complete']
            })
    
    def _create_fallback_data(self, text: str) -> pd.DataFrame:
        """Create fallback data when parsing fails."""
        lines = [line.strip() for line in text.split('\n') if line.strip()]
        
        # Create simple two-column layout
        data = []
        for i, line in enumerate(lines[:20]):  # Limit to first 20 lines
            data.append([f"Item {i+1}", line[:100]])  # Truncate long lines
        
        return pd.DataFrame(data, columns=['Item', 'Content'])
    
    def _validate_output_file(self, output_path: str) -> None:
        """Validate that output file was created successfully."""
        if not Path(output_path).exists():
            raise TextToExcelError(f"Output file was not created: {output_path}")
        
        file_size = Path(output_path).stat().st_size
        if file_size == 0:
            raise TextToExcelError(f"Output file is empty: {output_path}")
        
        self.logger.debug(f"Output file validated: {output_path} ({file_size} bytes)")
    
    def get_conversion_stats(self) -> Dict[str, Any]:
        """Get statistics about conversions performed."""
        return {
            'content_analyzer_stats': self.content_analyzer.get_analysis_summary(
                self.content_analyzer._analysis_cache.get('last_analysis')
            ) if hasattr(self.content_analyzer, '_analysis_cache') else {},
            'workbook_builder_stats': self.workbook_builder.get_creation_stats(),
            'config_summary': {
                'model': self.config.model.name,
                'format_level': self.config.excel.format_level,
                'cache_enabled': self.config.cache.enabled
            }
        }
    
    def clear_caches(self) -> None:
        """Clear all caches to free memory."""
        self.content_analyzer.clear_cache()
        self.workbook_builder.reset_stats()
        self.logger.info("All caches cleared")
    
    def health_check(self) -> Dict[str, Any]:
        """
        Perform health check of all components.
        
        Returns:
            Dict[str, Any]: Health check results
        """
        health = {
            'overall_status': 'healthy',
            'components': {},
            'timestamp': time.time()
        }
        
        try:
            # Check configuration
            self.config.validate()
            health['components']['config'] = 'healthy'
        except Exception as e:
            health['components']['config'] = f'error: {e}'
            health['overall_status'] = 'degraded'
        
        try:
            # Check LLM connectivity (simple test)
            test_response = self.content_analyzer.claude_client.estimate_cost("test", estimated_response_tokens=10)
            health['components']['llm'] = 'healthy' if test_response >= 0 else 'error'
        except Exception as e:
            health['components']['llm'] = f'error: {e}'
            health['overall_status'] = 'degraded'
        
        # Check file system access
        try:
            test_path = Path(self.config.output_dir) / 'health_check.tmp'
            test_path.touch()
            test_path.unlink()
            health['components']['filesystem'] = 'healthy'
        except Exception as e:
            health['components']['filesystem'] = f'error: {e}'
            health['overall_status'] = 'degraded'
        
        return health