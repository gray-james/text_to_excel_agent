"""
Chart builder for the Text to Excel Agent.

This module provides comprehensive chart and visualization creation
capabilities for Excel workbooks.
"""

from typing import Dict, Any, List, Optional, Tuple
import logging

try:
    from openpyxl.worksheet.worksheet import Worksheet
    from openpyxl.chart import (
        BarChart, LineChart, PieChart, ScatterChart, AreaChart,
        Reference, Series
    )
    from openpyxl.chart.axis import DateAxis, ValuesAxis
    from openpyxl.chart.layout import Layout, ManualLayout
except ImportError:
    raise ImportError("openpyxl is required. Install with: pip install openpyxl")

from ..core.config import Config
from ..llm.response_parser import ChartSpec
from ..utils.logger import get_logger


class ChartBuilder:
    """
    Professional chart builder for Excel visualizations.
    
    Features:
    - Multiple chart types (bar, line, pie, scatter, area)
    - Automatic data range detection
    - Professional styling and formatting
    - Chart positioning and sizing
    """
    
    def __init__(self, config: Config):
        """Initialize the chart builder."""
        self.config = config
        self.logger = get_logger(__name__)
        self._setup_chart_styles()
    
    def _setup_chart_styles(self) -> None:
        """Set up default chart styling configurations."""
        self.chart_styles = {
            'professional': {
                'colors': ['366092', '4F81BD', '9CBB58', 'F79646', '8064A2', '4BACC6'],
                'font_size': 11,
                'title_font_size': 14,
                'show_legend': True,
                'show_data_labels': False
            },
            'colorful': {
                'colors': ['FF6B6B', '4ECDC4', '45B7D1', '96CEB4', 'FFEAA7', 'DDA0DD'],
                'font_size': 10,
                'title_font_size': 13,
                'show_legend': True,
                'show_data_labels': True
            },
            'minimal': {
                'colors': ['2C3E50', '34495E', '7F8C8D', '95A5A6', 'BDC3C7', 'ECF0F1'],
                'font_size': 9,
                'title_font_size': 12,
                'show_legend': False,
                'show_data_labels': False
            }
        }
    
    def create_chart(self, chart_spec: ChartSpec, worksheet: Worksheet) -> Optional[Any]:
        """
        Create chart based on specification.
        
        Args:
            chart_spec: Chart specification
            worksheet: Target worksheet
            
        Returns:
            Chart object or None if creation failed
        """
        try:
            chart_type = chart_spec.chart_type.lower()
            
            if chart_type in ['bar', 'column']:
                return self._create_bar_chart(chart_spec, worksheet)
            elif chart_type == 'line':
                return self._create_line_chart(chart_spec, worksheet)
            elif chart_type == 'pie':
                return self._create_pie_chart(chart_spec, worksheet)
            elif chart_type == 'scatter':
                return self._create_scatter_chart(chart_spec, worksheet)
            elif chart_type == 'area':
                return self._create_area_chart(chart_spec, worksheet)
            else:
                self.logger.warning(f"Unsupported chart type: {chart_type}")
                return None
                
        except Exception as e:
            self.logger.error(f"Failed to create chart: {e}")
            return None
    
    def _create_bar_chart(self, chart_spec: ChartSpec, worksheet: Worksheet) -> BarChart:
        """Create bar/column chart."""
        chart = BarChart()
        chart.type = "col"  # Column chart
        chart.style = 10
        
        # Set title
        chart.title = chart_spec.title
        
        # Configure data
        data_ranges = self._get_data_ranges(chart_spec, worksheet)
        if data_ranges:
            data_ref = Reference(worksheet, 
                               min_col=data_ranges['data_min_col'],
                               min_row=data_ranges['data_min_row'],
                               max_col=data_ranges['data_max_col'],
                               max_row=data_ranges['data_max_row'])
            
            categories_ref = Reference(worksheet,
                                     min_col=data_ranges['cat_min_col'],
                                     min_row=data_ranges['cat_min_row'],
                                     max_row=data_ranges['cat_max_row'])
            
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(categories_ref)
        
        # Apply styling
        self._apply_chart_styling(chart, chart_spec)
        
        return chart
    
    def _create_line_chart(self, chart_spec: ChartSpec, worksheet: Worksheet) -> LineChart:
        """Create line chart."""
        chart = LineChart()
        chart.style = 12
        
        # Set title
        chart.title = chart_spec.title
        
        # Configure data
        data_ranges = self._get_data_ranges(chart_spec, worksheet)
        if data_ranges:
            data_ref = Reference(worksheet,
                               min_col=data_ranges['data_min_col'],
                               min_row=data_ranges['data_min_row'],
                               max_col=data_ranges['data_max_col'],
                               max_row=data_ranges['data_max_row'])
            
            categories_ref = Reference(worksheet,
                                     min_col=data_ranges['cat_min_col'],
                                     min_row=data_ranges['cat_min_row'],
                                     max_row=data_ranges['cat_max_row'])
            
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(categories_ref)
        
        # Apply styling
        self._apply_chart_styling(chart, chart_spec)
        
        return chart
    
    def _create_pie_chart(self, chart_spec: ChartSpec, worksheet: Worksheet) -> PieChart:
        """Create pie chart."""
        chart = PieChart()
        chart.style = 26
        
        # Set title
        chart.title = chart_spec.title
        
        # Configure data
        data_ranges = self._get_data_ranges(chart_spec, worksheet)
        if data_ranges:
            data_ref = Reference(worksheet,
                               min_col=data_ranges['data_min_col'],
                               min_row=data_ranges['data_min_row'],
                               max_col=data_ranges['data_max_col'],
                               max_row=data_ranges['data_max_row'])
            
            categories_ref = Reference(worksheet,
                                     min_col=data_ranges['cat_min_col'],
                                     min_row=data_ranges['cat_min_row'],
                                     max_row=data_ranges['cat_max_row'])
            
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(categories_ref)
        
        # Apply styling
        self._apply_chart_styling(chart, chart_spec)
        
        return chart
    
    def _create_scatter_chart(self, chart_spec: ChartSpec, worksheet: Worksheet) -> ScatterChart:
        """Create scatter chart."""
        chart = ScatterChart()
        chart.style = 18
        
        # Set title
        chart.title = chart_spec.title
        
        # Configure data
        data_ranges = self._get_data_ranges(chart_spec, worksheet)
        if data_ranges:
            # For scatter charts, we need X and Y data
            x_ref = Reference(worksheet,
                            min_col=data_ranges['cat_min_col'],
                            min_row=data_ranges['cat_min_row'],
                            max_row=data_ranges['cat_max_row'])
            
            y_ref = Reference(worksheet,
                            min_col=data_ranges['data_min_col'],
                            min_row=data_ranges['data_min_row'],
                            max_row=data_ranges['data_max_row'])
            
            series = Series(y_ref, x_ref, title_from_data=True)
            chart.series.append(series)
        
        # Apply styling
        self._apply_chart_styling(chart, chart_spec)
        
        return chart
    
    def _create_area_chart(self, chart_spec: ChartSpec, worksheet: Worksheet) -> AreaChart:
        """Create area chart."""
        chart = AreaChart()
        chart.style = 27
        
        # Set title
        chart.title = chart_spec.title
        
        # Configure data
        data_ranges = self._get_data_ranges(chart_spec, worksheet)
        if data_ranges:
            data_ref = Reference(worksheet,
                               min_col=data_ranges['data_min_col'],
                               min_row=data_ranges['data_min_row'],
                               max_col=data_ranges['data_max_col'],
                               max_row=data_ranges['data_max_row'])
            
            categories_ref = Reference(worksheet,
                                     min_col=data_ranges['cat_min_col'],
                                     min_row=data_ranges['cat_min_row'],
                                     max_row=data_ranges['cat_max_row'])
            
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(categories_ref)
        
        # Apply styling
        self._apply_chart_styling(chart, chart_spec)
        
        return chart
    
    def _get_data_ranges(self, chart_spec: ChartSpec, worksheet: Worksheet) -> Optional[Dict[str, int]]:
        """
        Determine data ranges for chart based on specification or auto-detection.
        
        Args:
            chart_spec: Chart specification
            worksheet: Source worksheet
            
        Returns:
            Dictionary with range coordinates or None
        """
        # If data series are specified in chart_spec, use those
        if chart_spec.data_series:
            # Parse data range from first series
            first_series = chart_spec.data_series[0]
            data_range = first_series.get('data_range', 'B1:B10')
            
            # Parse range (simple implementation)
            try:
                # Extract range coordinates
                range_parts = data_range.split(':')
                start_cell = range_parts[0]
                end_cell = range_parts[1] if len(range_parts) > 1 else start_cell
                
                # Convert to row/col numbers (simplified)
                from openpyxl.utils import coordinate_from_string, column_index_from_string
                
                start_col, start_row = coordinate_from_string(start_cell)
                end_col, end_row = coordinate_from_string(end_cell)
                
                return {
                    'data_min_col': column_index_from_string(start_col),
                    'data_min_row': start_row,
                    'data_max_col': column_index_from_string(end_col),
                    'data_max_row': end_row,
                    'cat_min_col': 1,  # Assume categories in first column
                    'cat_min_row': 2,
                    'cat_max_row': end_row
                }
            except:
                pass
        
        # Auto-detect data range
        if worksheet.max_row <= 1 or worksheet.max_column <= 1:
            return None
        
        # Use first column as categories, second column as data
        return {
            'data_min_col': 2,
            'data_min_row': 2,
            'data_max_col': min(worksheet.max_column, 2),
            'data_max_row': worksheet.max_row,
            'cat_min_col': 1,
            'cat_min_row': 2,
            'cat_max_row': worksheet.max_row
        }
    
    def _apply_chart_styling(self, chart: Any, chart_spec: ChartSpec) -> None:
        """Apply styling to chart based on specification."""
        # Get style configuration
        style_name = chart_spec.styling.get('color_scheme', 'professional')
        style_config = self.chart_styles.get(style_name, self.chart_styles['professional'])
        
        # Configure legend
        if chart_spec.styling.get('show_legend', style_config['show_legend']):
            chart.legend.position = 'r'  # Right side
        else:
            chart.legend = None
        
        # Configure data labels
        if chart_spec.styling.get('show_data_labels', style_config['show_data_labels']):
            if hasattr(chart, 'series') and chart.series:
                for series in chart.series:
                    if hasattr(series, 'dLbls'):
                        series.dLbls = True
        
        # Set chart size if specified
        if 'width' in chart_spec.position:
            chart.width = chart_spec.position['width'] / 7  # Convert pixels to Excel units
        if 'height' in chart_spec.position:
            chart.height = chart_spec.position['height'] / 20  # Convert pixels to Excel units
    
    def create_chart_from_data(self, worksheet: Worksheet, chart_type: str,
                             data_range: str, title: str = "",
                             position: str = "E2") -> Optional[Any]:
        """
        Create chart directly from data range.
        
        Args:
            worksheet: Source worksheet
            chart_type: Type of chart to create
            data_range: Excel range containing data
            title: Chart title
            position: Position to place chart
            
        Returns:
            Chart object or None
        """
        try:
            # Create chart spec
            chart_spec = ChartSpec(
                chart_type=chart_type,
                title=title,
                description="Auto-generated chart",
                data_series=[{'data_range': data_range}],
                axes={},
                styling={'color_scheme': 'professional'},
                position={'anchor_cell': position},
                priority=1,
                use_case="data_visualization"
            )
            
            return self.create_chart(chart_spec, worksheet)
            
        except Exception as e:
            self.logger.error(f"Failed to create chart from data: {e}")
            return None
    
    def suggest_chart_type(self, data_info: Dict[str, Any]) -> str:
        """
        Suggest appropriate chart type based on data characteristics.
        
        Args:
            data_info: Information about the data
            
        Returns:
            Suggested chart type
        """
        # Simple heuristics for chart type suggestion
        row_count = data_info.get('row_count', 0)
        column_count = data_info.get('column_count', 0)
        data_types = data_info.get('data_types', [])
        
        # If only one data column, suggest pie chart for categorical data
        if column_count == 2 and row_count <= 10:
            return 'pie'
        
        # If time series data, suggest line chart
        if 'date' in data_types or 'time' in data_types:
            return 'line'
        
        # If multiple numeric columns, suggest bar chart
        if column_count > 2 and 'number' in data_types:
            return 'bar'
        
        # Default to column chart
        return 'column'
    
    def create_dashboard_charts(self, worksheet: Worksheet, 
                              layout: str = "grid") -> List[Any]:
        """
        Create multiple charts for dashboard layout.
        
        Args:
            worksheet: Source worksheet
            layout: Layout style (grid, vertical, horizontal)
            
        Returns:
            List of created charts
        """
        charts = []
        
        if worksheet.max_row <= 1 or worksheet.max_column <= 1:
            return charts
        
        try:
            # Create summary chart (first numeric column)
            summary_chart = self.create_chart_from_data(
                worksheet, 'column', 'A1:B10', 
                "Summary", "E2"
            )
            if summary_chart:
                charts.append(summary_chart)
            
            # Create trend chart if enough data
            if worksheet.max_column >= 3:
                trend_chart = self.create_chart_from_data(
                    worksheet, 'line', 'A1:C10',
                    "Trend Analysis", "E18"
                )
                if trend_chart:
                    charts.append(trend_chart)
            
        except Exception as e:
            self.logger.error(f"Failed to create dashboard charts: {e}")
        
        return charts
    
    def get_chart_recommendations(self, data_analysis: Dict[str, Any]) -> List[Dict[str, Any]]:
        """
        Get chart recommendations based on data analysis.
        
        Args:
            data_analysis: Results from data analysis
            
        Returns:
            List of chart recommendations
        """
        recommendations = []
        
        # Analyze data characteristics
        entities = data_analysis.get('entities', [])
        patterns = data_analysis.get('patterns', [])
        
        # Recommend charts based on detected patterns
        for pattern in patterns:
            if 'numeric' in pattern.get('type', ''):
                recommendations.append({
                    'chart_type': 'bar',
                    'title': f"{pattern.get('name', 'Data')} Comparison",
                    'description': 'Compare numeric values across categories',
                    'priority': 8
                })
            
            elif 'temporal' in pattern.get('type', ''):
                recommendations.append({
                    'chart_type': 'line',
                    'title': f"{pattern.get('name', 'Data')} Over Time",
                    'description': 'Show trends and changes over time',
                    'priority': 9
                })
        
        # Sort by priority
        recommendations.sort(key=lambda x: x.get('priority', 0), reverse=True)
        
        return recommendations[:3]  # Return top 3 recommendations