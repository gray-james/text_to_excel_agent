"""
Workbook builder for the Text to Excel Agent.

This module provides comprehensive Excel workbook creation capabilities with
multi-worksheet support, data population, and advanced Excel features.
"""

import os
from typing import Dict, Any, List, Optional, Tuple, Union
from dataclasses import dataclass
from pathlib import Path
import logging
import pandas as pd
from datetime import datetime

try:
    from openpyxl import Workbook
    from openpyxl.worksheet.worksheet import Worksheet
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils.dataframe import dataframe_to_rows
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.chart import BarChart, LineChart, PieChart, ScatterChart
    from openpyxl.drawing.image import Image
except ImportError:
    raise ImportError("openpyxl is required. Install with: pip install openpyxl")

from ..core.config import Config
from ..llm.response_parser import AnalysisResult, WorksheetSpec, FormulaSpec, ChartSpec
from ..utils.exceptions import ExcelGenerationError
from ..utils.logger import get_logger, PerformanceLogger
from .formatter import ExcelFormatter
from .formula_engine import FormulaEngine
from .chart_builder import ChartBuilder


@dataclass
class WorkbookResult:
    """Result of workbook creation."""
    success: bool
    file_path: str
    worksheet_count: int
    chart_count: int
    formula_count: int
    processing_time: float
    error: Optional[str] = None
    warnings: List[str] = None


class WorkbookBuilder:
    """
    Advanced Excel workbook builder with enterprise-level features.
    
    Features:
    - Multi-worksheet creation and management
    - Data population from various sources
    - Advanced formatting and styling
    - Formula integration
    - Chart and visualization support
    - Data validation and protection
    - Performance optimization
    """
    
    def __init__(self, config: Config):
        """
        Initialize the workbook builder.
        
        Args:
            config: Application configuration
        """
        self.config = config
        self.logger = get_logger(__name__)
        self.formatter = ExcelFormatter(config)
        self.formula_engine = FormulaEngine(config)
        self.chart_builder = ChartBuilder(config)
        
        # Track creation statistics
        self.stats = {
            'worksheets_created': 0,
            'rows_written': 0,
            'formulas_added': 0,
            'charts_created': 0,
            'formatting_operations': 0
        }
    
    def create_workbook_from_analysis(self, analysis: AnalysisResult, 
                                    output_path: str,
                                    data: Optional[Dict[str, Any]] = None) -> WorkbookResult:
        """
        Create Excel workbook from analysis results.
        
        Args:
            analysis: Analysis result containing Excel specifications
            output_path: Path where to save the Excel file
            data: Optional data to populate the workbook
            
        Returns:
            WorkbookResult: Result of workbook creation
        """
        start_time = datetime.now()
        
        try:
            with PerformanceLogger("Workbook creation"):
                # Create new workbook
                workbook = Workbook()
                
                # Remove default worksheet if we have custom ones
                if analysis.worksheets:
                    workbook.remove(workbook.active)
                
                # Create worksheets
                worksheet_map = {}
                for ws_spec in analysis.worksheets:
                    worksheet = self._create_worksheet(workbook, ws_spec, data)
                    worksheet_map[ws_spec.name] = worksheet
                
                # Add formulas
                if analysis.formulas:
                    self._add_formulas(workbook, analysis.formulas, worksheet_map)
                
                # Add charts
                if analysis.charts:
                    self._add_charts(workbook, analysis.charts, worksheet_map)
                
                # Apply protection if specified
                if analysis.protection:
                    self._apply_protection(workbook, analysis.protection)
                
                # Add named ranges
                if analysis.named_ranges:
                    self._add_named_ranges(workbook, analysis.named_ranges)
                
                # Save workbook
                self._save_workbook(workbook, output_path)
                
                processing_time = (datetime.now() - start_time).total_seconds()
                
                result = WorkbookResult(
                    success=True,
                    file_path=output_path,
                    worksheet_count=len(analysis.worksheets) or 1,
                    chart_count=len(analysis.charts),
                    formula_count=len(analysis.formulas),
                    processing_time=processing_time,
                    warnings=[]
                )
                
                self.logger.info(f"Workbook created successfully: {output_path}")
                return result
                
        except Exception as e:
            processing_time = (datetime.now() - start_time).total_seconds()
            error_msg = f"Failed to create workbook: {e}"
            self.logger.error(error_msg)
            
            return WorkbookResult(
                success=False,
                file_path=output_path,
                worksheet_count=0,
                chart_count=0,
                formula_count=0,
                processing_time=processing_time,
                error=error_msg
            )
    
    def create_simple_workbook(self, data: Union[pd.DataFrame, List[List[Any]]], 
                             output_path: str,
                             headers: Optional[List[str]] = None,
                             format_level: str = "basic") -> WorkbookResult:
        """
        Create a simple workbook from tabular data.
        
        Args:
            data: Data to populate the workbook
            output_path: Path where to save the Excel file
            headers: Optional column headers
            format_level: Formatting level (basic, advanced, enterprise)
            
        Returns:
            WorkbookResult: Result of workbook creation
        """
        start_time = datetime.now()
        
        try:
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Data"
            
            # Convert data to DataFrame if needed
            if isinstance(data, list):
                df = pd.DataFrame(data, columns=headers)
            else:
                df = data
            
            # Populate worksheet
            self._populate_worksheet_with_dataframe(worksheet, df)
            
            # Apply formatting based on level
            if format_level in ["advanced", "enterprise"]:
                self.formatter.format_worksheet(worksheet, format_level)
            
            # Save workbook
            self._save_workbook(workbook, output_path)
            
            processing_time = (datetime.now() - start_time).total_seconds()
            
            return WorkbookResult(
                success=True,
                file_path=output_path,
                worksheet_count=1,
                chart_count=0,
                formula_count=0,
                processing_time=processing_time
            )
            
        except Exception as e:
            processing_time = (datetime.now() - start_time).total_seconds()
            error_msg = f"Failed to create simple workbook: {e}"
            self.logger.error(error_msg)
            
            return WorkbookResult(
                success=False,
                file_path=output_path,
                worksheet_count=0,
                chart_count=0,
                formula_count=0,
                processing_time=processing_time,
                error=error_msg
            )
    
    def _create_worksheet(self, workbook: Workbook, ws_spec: WorksheetSpec, 
                         data: Optional[Dict[str, Any]] = None) -> Worksheet:
        """Create and configure a worksheet based on specification."""
        # Create worksheet
        worksheet = workbook.create_sheet(title=ws_spec.name)
        self.stats['worksheets_created'] += 1
        
        # Set tab color if specified
        if ws_spec.tab_color:
            try:
                worksheet.sheet_properties.tabColor = ws_spec.tab_color.replace('#', '')
            except Exception as e:
                self.logger.warning(f"Failed to set tab color: {e}")
        
        # Configure layout
        if ws_spec.layout:
            self._configure_worksheet_layout(worksheet, ws_spec.layout)
        
        # Add columns and data
        if ws_spec.columns:
            self._setup_worksheet_columns(worksheet, ws_spec.columns, data)
        elif data and ws_spec.name in data:
            # Use data if available
            worksheet_data = data[ws_spec.name]
            if isinstance(worksheet_data, pd.DataFrame):
                self._populate_worksheet_with_dataframe(worksheet, worksheet_data)
            elif isinstance(worksheet_data, list):
                self._populate_worksheet_with_list(worksheet, worksheet_data)
        
        # Apply styling
        if ws_spec.styling:
            self.formatter.apply_worksheet_styling(worksheet, ws_spec.styling)
        
        # Apply conditional formatting
        if ws_spec.conditional_formatting:
            self.formatter.apply_conditional_formatting(worksheet, ws_spec.conditional_formatting)
        
        return worksheet
    
    def _configure_worksheet_layout(self, worksheet: Worksheet, layout: Dict[str, Any]) -> None:
        """Configure worksheet layout settings."""
        # Set freeze panes
        if 'freeze_panes' in layout:
            try:
                worksheet.freeze_panes = layout['freeze_panes']
            except Exception as e:
                self.logger.warning(f"Failed to set freeze panes: {e}")
        
        # Set print area
        if 'print_area' in layout:
            try:
                worksheet.print_area = layout['print_area']
            except Exception as e:
                self.logger.warning(f"Failed to set print area: {e}")
        
        # Set page setup
        if 'page_setup' in layout:
            page_setup = layout['page_setup']
            if 'orientation' in page_setup:
                worksheet.page_setup.orientation = page_setup['orientation']
            if 'paperSize' in page_setup:
                worksheet.page_setup.paperSize = page_setup['paperSize']
    
    def _setup_worksheet_columns(self, worksheet: Worksheet, columns: List[Dict[str, Any]], 
                                data: Optional[Dict[str, Any]] = None) -> None:
        """Set up worksheet columns based on specification."""
        # Add headers
        for col_idx, col_spec in enumerate(columns, 1):
            cell = worksheet.cell(row=1, column=col_idx)
            cell.value = col_spec.get('name', f'Column {col_idx}')
            
            # Set column width
            if 'width' in col_spec:
                column_letter = get_column_letter(col_idx)
                worksheet.column_dimensions[column_letter].width = col_spec['width']
        
        # Add sample data if no real data provided
        if not data:
            self._add_sample_data(worksheet, columns)
    
    def _add_sample_data(self, worksheet: Worksheet, columns: List[Dict[str, Any]]) -> None:
        """Add sample data to demonstrate the structure."""
        sample_data = []
        
        for col_spec in columns:
            data_type = col_spec.get('data_type', 'text')
            
            if data_type == 'number':
                sample_data.append([100, 200, 300])
            elif data_type == 'currency':
                sample_data.append(['$1,000', '$2,000', '$3,000'])
            elif data_type == 'date':
                sample_data.append(['2024-01-01', '2024-02-01', '2024-03-01'])
            elif data_type == 'percentage':
                sample_data.append(['10%', '20%', '30%'])
            else:
                sample_data.append(['Sample 1', 'Sample 2', 'Sample 3'])
        
        # Transpose and add to worksheet
        for row_idx in range(3):  # 3 sample rows
            for col_idx, col_data in enumerate(sample_data, 1):
                cell = worksheet.cell(row=row_idx + 2, column=col_idx)
                cell.value = col_data[row_idx] if row_idx < len(col_data) else ''
        
        self.stats['rows_written'] += 3
    
    def _populate_worksheet_with_dataframe(self, worksheet: Worksheet, df: pd.DataFrame) -> None:
        """Populate worksheet with pandas DataFrame."""
        # Add data to worksheet
        for r in dataframe_to_rows(df, index=False, header=True):
            worksheet.append(r)
        
        self.stats['rows_written'] += len(df) + 1  # +1 for header
        
        # Auto-adjust column widths
        self._auto_adjust_column_widths(worksheet)
    
    def _populate_worksheet_with_list(self, worksheet: Worksheet, data: List[List[Any]]) -> None:
        """Populate worksheet with list of lists."""
        for row_data in data:
            worksheet.append(row_data)
        
        self.stats['rows_written'] += len(data)
        
        # Auto-adjust column widths
        self._auto_adjust_column_widths(worksheet)
    
    def _auto_adjust_column_widths(self, worksheet: Worksheet) -> None:
        """Auto-adjust column widths based on content."""
        for column in worksheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
            worksheet.column_dimensions[column_letter].width = adjusted_width
    
    def _add_formulas(self, workbook: Workbook, formulas: List[FormulaSpec], 
                     worksheet_map: Dict[str, Worksheet]) -> None:
        """Add formulas to the workbook."""
        for formula_spec in formulas:
            try:
                # Determine target worksheet
                if formula_spec.worksheet and formula_spec.worksheet in worksheet_map:
                    worksheet = worksheet_map[formula_spec.worksheet]
                else:
                    worksheet = workbook.active
                
                # Add formula to specified cell
                if formula_spec.cell:
                    cell = worksheet[formula_spec.cell]
                    cell.value = formula_spec.formula
                    
                    # Add comment with description
                    if formula_spec.description:
                        cell.comment = formula_spec.description
                
                self.stats['formulas_added'] += 1
                
            except Exception as e:
                self.logger.warning(f"Failed to add formula {formula_spec.formula}: {e}")
    
    def _add_charts(self, workbook: Workbook, charts: List[ChartSpec], 
                   worksheet_map: Dict[str, Worksheet]) -> None:
        """Add charts to the workbook."""
        for chart_spec in charts:
            try:
                # Determine target worksheet
                worksheet_name = chart_spec.position.get('worksheet', 'Data')
                if worksheet_name in worksheet_map:
                    worksheet = worksheet_map[worksheet_name]
                else:
                    worksheet = workbook.active
                
                # Create chart using chart builder
                chart = self.chart_builder.create_chart(chart_spec, worksheet)
                
                if chart:
                    # Position chart
                    anchor_cell = chart_spec.position.get('anchor_cell', 'E2')
                    worksheet.add_chart(chart, anchor_cell)
                    
                    self.stats['charts_created'] += 1
                
            except Exception as e:
                self.logger.warning(f"Failed to add chart {chart_spec.title}: {e}")
    
    def _apply_protection(self, workbook: Workbook, protection: Dict[str, Any]) -> None:
        """Apply workbook and worksheet protection."""
        try:
            # Protect workbook structure
            if protection.get('protect_workbook', False):
                workbook.security.workbookPassword = 'protected'
                workbook.security.lockStructure = True
            
            # Protect specific worksheets
            protected_sheets = protection.get('protect_worksheets', [])
            for sheet_name in protected_sheets:
                if sheet_name in workbook.sheetnames:
                    worksheet = workbook[sheet_name]
                    worksheet.protection.sheet = True
                    worksheet.protection.password = 'protected'
            
        except Exception as e:
            self.logger.warning(f"Failed to apply protection: {e}")
    
    def _add_named_ranges(self, workbook: Workbook, named_ranges: List[Dict[str, Any]]) -> None:
        """Add named ranges to the workbook."""
        for named_range in named_ranges:
            try:
                name = named_range.get('name')
                range_ref = named_range.get('range')
                
                if name and range_ref:
                    workbook.create_named_range(name, workbook.active, range_ref)
                
            except Exception as e:
                self.logger.warning(f"Failed to add named range {named_range}: {e}")
    
    def _save_workbook(self, workbook: Workbook, output_path: str) -> None:
        """Save workbook to file."""
        # Ensure output directory exists
        output_dir = Path(output_path).parent
        output_dir.mkdir(parents=True, exist_ok=True)
        
        # Save workbook
        workbook.save(output_path)
        
        # Verify file was created
        if not os.path.exists(output_path):
            raise ExcelGenerationError(f"Failed to create file: {output_path}")
        
        file_size = os.path.getsize(output_path)
        self.logger.info(f"Workbook saved: {output_path} ({file_size} bytes)")
    
    def create_template_workbook(self, template_type: str, output_path: str) -> WorkbookResult:
        """
        Create a template workbook for specific use cases.
        
        Args:
            template_type: Type of template (financial, project, data, report)
            output_path: Path where to save the template
            
        Returns:
            WorkbookResult: Result of template creation
        """
        start_time = datetime.now()
        
        try:
            workbook = Workbook()
            workbook.remove(workbook.active)  # Remove default sheet
            
            if template_type == 'financial':
                self._create_financial_template(workbook)
            elif template_type == 'project':
                self._create_project_template(workbook)
            elif template_type == 'data':
                self._create_data_template(workbook)
            elif template_type == 'report':
                self._create_report_template(workbook)
            else:
                self._create_basic_template(workbook)
            
            self._save_workbook(workbook, output_path)
            
            processing_time = (datetime.now() - start_time).total_seconds()
            
            return WorkbookResult(
                success=True,
                file_path=output_path,
                worksheet_count=len(workbook.worksheets),
                chart_count=0,
                formula_count=0,
                processing_time=processing_time
            )
            
        except Exception as e:
            processing_time = (datetime.now() - start_time).total_seconds()
            error_msg = f"Failed to create template: {e}"
            self.logger.error(error_msg)
            
            return WorkbookResult(
                success=False,
                file_path=output_path,
                worksheet_count=0,
                chart_count=0,
                formula_count=0,
                processing_time=processing_time,
                error=error_msg
            )
    
    def _create_financial_template(self, workbook: Workbook) -> None:
        """Create financial template with income statement, balance sheet, etc."""
        # Income Statement
        income_sheet = workbook.create_sheet("Income Statement")
        income_headers = ["Account", "Q1", "Q2", "Q3", "Q4", "Total"]
        for col, header in enumerate(income_headers, 1):
            income_sheet.cell(row=1, column=col, value=header)
        
        # Balance Sheet
        balance_sheet = workbook.create_sheet("Balance Sheet")
        balance_headers = ["Account", "Current Year", "Previous Year", "Change"]
        for col, header in enumerate(balance_headers, 1):
            balance_sheet.cell(row=1, column=col, value=header)
        
        # Cash Flow
        cashflow_sheet = workbook.create_sheet("Cash Flow")
        cashflow_headers = ["Category", "Jan", "Feb", "Mar", "Apr", "May", "Jun"]
        for col, header in enumerate(cashflow_headers, 1):
            cashflow_sheet.cell(row=1, column=col, value=header)
    
    def _create_project_template(self, workbook: Workbook) -> None:
        """Create project management template."""
        # Tasks
        tasks_sheet = workbook.create_sheet("Tasks")
        task_headers = ["Task ID", "Task Name", "Assigned To", "Start Date", "End Date", "Status", "Priority"]
        for col, header in enumerate(task_headers, 1):
            tasks_sheet.cell(row=1, column=col, value=header)
        
        # Timeline
        timeline_sheet = workbook.create_sheet("Timeline")
        timeline_headers = ["Phase", "Start", "End", "Duration", "Dependencies"]
        for col, header in enumerate(timeline_headers, 1):
            timeline_sheet.cell(row=1, column=col, value=header)
        
        # Resources
        resources_sheet = workbook.create_sheet("Resources")
        resource_headers = ["Resource", "Type", "Cost", "Availability", "Allocation"]
        for col, header in enumerate(resource_headers, 1):
            resources_sheet.cell(row=1, column=col, value=header)
    
    def _create_data_template(self, workbook: Workbook) -> None:
        """Create data analysis template."""
        # Raw Data
        data_sheet = workbook.create_sheet("Raw Data")
        data_headers = ["ID", "Category", "Value", "Date", "Source"]
        for col, header in enumerate(data_headers, 1):
            data_sheet.cell(row=1, column=col, value=header)
        
        # Summary
        summary_sheet = workbook.create_sheet("Summary")
        summary_headers = ["Metric", "Value", "Target", "Variance", "Status"]
        for col, header in enumerate(summary_headers, 1):
            summary_sheet.cell(row=1, column=col, value=header)
    
    def _create_report_template(self, workbook: Workbook) -> None:
        """Create reporting template."""
        # Executive Summary
        exec_sheet = workbook.create_sheet("Executive Summary")
        exec_sheet.cell(row=1, column=1, value="Executive Summary")
        
        # Detailed Data
        detail_sheet = workbook.create_sheet("Detailed Data")
        detail_headers = ["Item", "Description", "Value", "Notes"]
        for col, header in enumerate(detail_headers, 1):
            detail_sheet.cell(row=1, column=col, value=header)
        
        # Charts
        charts_sheet = workbook.create_sheet("Charts")
        charts_sheet.cell(row=1, column=1, value="Visualizations")
    
    def _create_basic_template(self, workbook: Workbook) -> None:
        """Create basic data template."""
        data_sheet = workbook.create_sheet("Data")
        headers = ["Column 1", "Column 2", "Column 3", "Column 4"]
        for col, header in enumerate(headers, 1):
            data_sheet.cell(row=1, column=col, value=header)
    
    def get_creation_stats(self) -> Dict[str, Any]:
        """Get statistics about workbook creation."""
        return self.stats.copy()
    
    def reset_stats(self) -> None:
        """Reset creation statistics."""
        self.stats = {
            'worksheets_created': 0,
            'rows_written': 0,
            'formulas_added': 0,
            'charts_created': 0,
            'formatting_operations': 0
        }