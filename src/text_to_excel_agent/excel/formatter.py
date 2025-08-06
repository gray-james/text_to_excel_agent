"""
Excel formatter for the Text to Excel Agent.

This module provides comprehensive Excel formatting capabilities including
styling, conditional formatting, and professional presentation.
"""

from typing import Dict, Any, List, Optional, Union
import logging

try:
    from openpyxl.worksheet.worksheet import Worksheet
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, NamedStyle
    from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, IconSetRule
    from openpyxl.utils import get_column_letter
except ImportError:
    raise ImportError("openpyxl is required. Install with: pip install openpyxl")

from ..core.config import Config
from ..utils.logger import get_logger


class ExcelFormatter:
    """
    Professional Excel formatter with enterprise-level styling capabilities.
    """
    
    def __init__(self, config: Config):
        """Initialize the formatter with configuration."""
        self.config = config
        self.logger = get_logger(__name__)
        self._setup_default_styles()
    
    def _setup_default_styles(self) -> None:
        """Set up default styling configurations."""
        self.default_styles = {
            'header': {
                'font': Font(bold=True, color='FFFFFF'),
                'fill': PatternFill(start_color='366092', end_color='366092', fill_type='solid'),
                'alignment': Alignment(horizontal='center', vertical='center')
            },
            'data': {
                'font': Font(name='Calibri', size=11),
                'alignment': Alignment(horizontal='left', vertical='center')
            },
            'number': {
                'font': Font(name='Calibri', size=11),
                'alignment': Alignment(horizontal='right', vertical='center'),
                'number_format': '#,##0.00'
            },
            'currency': {
                'font': Font(name='Calibri', size=11),
                'alignment': Alignment(horizontal='right', vertical='center'),
                'number_format': '$#,##0.00'
            },
            'percentage': {
                'font': Font(name='Calibri', size=11),
                'alignment': Alignment(horizontal='right', vertical='center'),
                'number_format': '0.00%'
            },
            'date': {
                'font': Font(name='Calibri', size=11),
                'alignment': Alignment(horizontal='center', vertical='center'),
                'number_format': 'MM/DD/YYYY'
            }
        }
    
    def format_worksheet(self, worksheet: Worksheet, format_level: str = "advanced") -> None:
        """Apply formatting to entire worksheet."""
        if format_level == "basic":
            self._apply_basic_formatting(worksheet)
        elif format_level == "advanced":
            self._apply_advanced_formatting(worksheet)
        elif format_level == "enterprise":
            self._apply_enterprise_formatting(worksheet)
    
    def _apply_basic_formatting(self, worksheet: Worksheet) -> None:
        """Apply basic formatting."""
        # Format header row
        if worksheet.max_row > 0:
            for cell in worksheet[1]:
                if cell.value:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color='D3D3D3', end_color='D3D3D3', fill_type='solid')
    
    def _apply_advanced_formatting(self, worksheet: Worksheet) -> None:
        """Apply advanced formatting."""
        self._apply_basic_formatting(worksheet)
        
        # Add borders
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for row in worksheet.iter_rows():
            for cell in row:
                if cell.value:
                    cell.border = thin_border
        
        # Auto-adjust column widths
        for column in worksheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width
    
    def _apply_enterprise_formatting(self, worksheet: Worksheet) -> None:
        """Apply enterprise-level formatting."""
        self._apply_advanced_formatting(worksheet)
        
        # Add alternating row colors
        light_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
        
        for row_num in range(2, worksheet.max_row + 1):
            if row_num % 2 == 0:
                for cell in worksheet[row_num]:
                    if not cell.fill.start_color.rgb or cell.fill.start_color.rgb == '00000000':
                        cell.fill = light_fill
    
    def apply_worksheet_styling(self, worksheet: Worksheet, styling: Dict[str, Any]) -> None:
        """Apply custom styling to worksheet."""
        # Apply header styling
        if 'header_style' in styling:
            self._apply_header_styling(worksheet, styling['header_style'])
        
        # Apply data styling
        if 'data_style' in styling:
            self._apply_data_styling(worksheet, styling['data_style'])
    
    def _apply_header_styling(self, worksheet: Worksheet, header_style: Dict[str, Any]) -> None:
        """Apply styling to header row."""
        if worksheet.max_row == 0:
            return
        
        font_config = {}
        if 'font' in header_style:
            font_config['name'] = header_style['font']
        if 'font_size' in header_style:
            font_config['size'] = header_style['font_size']
        if 'bold' in header_style:
            font_config['bold'] = header_style['bold']
        if 'text_color' in header_style:
            font_config['color'] = header_style['text_color'].replace('#', '')
        
        fill_config = {}
        if 'background_color' in header_style:
            fill_config = PatternFill(
                start_color=header_style['background_color'].replace('#', ''),
                end_color=header_style['background_color'].replace('#', ''),
                fill_type='solid'
            )
        
        for cell in worksheet[1]:
            if cell.value:
                if font_config:
                    cell.font = Font(**font_config)
                if fill_config:
                    cell.fill = fill_config
                cell.alignment = Alignment(horizontal='center', vertical='center')
    
    def _apply_data_styling(self, worksheet: Worksheet, data_style: Dict[str, Any]) -> None:
        """Apply styling to data rows."""
        font_config = {}
        if 'font' in data_style:
            font_config['name'] = data_style['font']
        if 'font_size' in data_style:
            font_config['size'] = data_style['font_size']
        
        for row_num in range(2, worksheet.max_row + 1):
            for cell in worksheet[row_num]:
                if cell.value and font_config:
                    cell.font = Font(**font_config)
    
    def apply_conditional_formatting(self, worksheet: Worksheet, 
                                   formatting_rules: List[Dict[str, Any]]) -> None:
        """Apply conditional formatting rules."""
        for rule in formatting_rules:
            try:
                cell_range = rule.get('range', 'A1:Z1000')
                condition = rule.get('condition', 'cellValue')
                format_config = rule.get('format', {})
                
                if condition == 'colorScale':
                    # Color scale formatting
                    color_scale = ColorScaleRule(
                        start_type='min',
                        start_color='FF0000',  # Red
                        end_type='max',
                        end_color='00FF00'     # Green
                    )
                    worksheet.conditional_formatting.add(cell_range, color_scale)
                
                elif condition == 'dataBar':
                    # Data bar formatting
                    data_bar = DataBarRule(
                        start_type='min',
                        end_type='max',
                        color='0066CC'
                    )
                    worksheet.conditional_formatting.add(cell_range, data_bar)
                
            except Exception as e:
                self.logger.warning(f"Failed to apply conditional formatting: {e}")