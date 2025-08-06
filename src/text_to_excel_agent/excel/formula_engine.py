"""
Formula engine for the Text to Excel Agent.

This module provides intelligent Excel formula generation and management
capabilities for creating dynamic and calculated Excel content.
"""

from typing import Dict, Any, List, Optional, Tuple
import re
import logging

try:
    from openpyxl.worksheet.worksheet import Worksheet
    from openpyxl.utils import get_column_letter, column_index_from_string
except ImportError:
    raise ImportError("openpyxl is required. Install with: pip install openpyxl")

from ..core.config import Config
from ..llm.response_parser import FormulaSpec
from ..utils.logger import get_logger
from ..utils.exceptions import ExcelGenerationError


class FormulaEngine:
    """
    Intelligent Excel formula engine for generating and managing formulas.
    
    Features:
    - Automatic formula generation based on data patterns
    - Formula validation and error checking
    - Dynamic range references
    - Common business calculation templates
    """
    
    def __init__(self, config: Config):
        """Initialize the formula engine."""
        self.config = config
        self.logger = get_logger(__name__)
        self._setup_formula_templates()
    
    def _setup_formula_templates(self) -> None:
        """Set up common formula templates."""
        self.formula_templates = {
            'sum': {
                'pattern': '=SUM({range})',
                'description': 'Sum of values in range',
                'data_types': ['number', 'currency']
            },
            'average': {
                'pattern': '=AVERAGE({range})',
                'description': 'Average of values in range',
                'data_types': ['number', 'currency']
            },
            'count': {
                'pattern': '=COUNT({range})',
                'description': 'Count of numeric values in range',
                'data_types': ['number', 'currency']
            },
            'counta': {
                'pattern': '=COUNTA({range})',
                'description': 'Count of non-empty cells in range',
                'data_types': ['text', 'number', 'date']
            },
            'max': {
                'pattern': '=MAX({range})',
                'description': 'Maximum value in range',
                'data_types': ['number', 'currency', 'date']
            },
            'min': {
                'pattern': '=MIN({range})',
                'description': 'Minimum value in range',
                'data_types': ['number', 'currency', 'date']
            },
            'percentage_change': {
                'pattern': '=({current}-{previous})/{previous}',
                'description': 'Percentage change between two values',
                'data_types': ['number', 'currency']
            },
            'running_total': {
                'pattern': '=SUM($A$2:A2)',
                'description': 'Running total (cumulative sum)',
                'data_types': ['number', 'currency']
            },
            'vlookup': {
                'pattern': '=VLOOKUP({lookup_value},{table_array},{col_index_num},FALSE)',
                'description': 'Vertical lookup from table',
                'data_types': ['text', 'number']
            },
            'if_condition': {
                'pattern': '=IF({condition},{value_if_true},{value_if_false})',
                'description': 'Conditional logic',
                'data_types': ['text', 'number', 'currency']
            },
            'concatenate': {
                'pattern': '=CONCATENATE({text1},{text2})',
                'description': 'Combine text values',
                'data_types': ['text']
            },
            'date_diff': {
                'pattern': '={end_date}-{start_date}',
                'description': 'Difference between dates',
                'data_types': ['date']
            }
        }
    
    def generate_formulas_for_data(self, worksheet: Worksheet, 
                                 data_info: Dict[str, Any]) -> List[FormulaSpec]:
        """
        Generate appropriate formulas based on data characteristics.
        
        Args:
            worksheet: Target worksheet
            data_info: Information about the data structure
            
        Returns:
            List[FormulaSpec]: Generated formula specifications
        """
        formulas = []
        
        # Analyze data to determine appropriate formulas
        if worksheet.max_row <= 1:
            return formulas
        
        # Get data range
        data_start_row = 2
        data_end_row = worksheet.max_row
        
        # Generate formulas for each column
        for col_num in range(1, worksheet.max_column + 1):
            column_letter = get_column_letter(col_num)
            
            # Analyze column data type
            column_type = self._analyze_column_type(worksheet, col_num)
            
            if column_type in ['number', 'currency']:
                # Add sum formula
                sum_cell = f"{column_letter}{data_end_row + 2}"
                sum_range = f"{column_letter}{data_start_row}:{column_letter}{data_end_row}"
                
                formulas.append(FormulaSpec(
                    cell=sum_cell,
                    formula=f"=SUM({sum_range})",
                    description=f"Sum of {worksheet.cell(1, col_num).value or 'Column ' + column_letter}",
                    data_type="number",
                    error_handling="IFERROR",
                    dependencies=[sum_range]
                ))
                
                # Add average formula
                avg_cell = f"{column_letter}{data_end_row + 3}"
                formulas.append(FormulaSpec(
                    cell=avg_cell,
                    formula=f"=AVERAGE({sum_range})",
                    description=f"Average of {worksheet.cell(1, col_num).value or 'Column ' + column_letter}",
                    data_type="number",
                    error_handling="IFERROR",
                    dependencies=[sum_range]
                ))
        
        # Generate percentage calculations if applicable
        if worksheet.max_column >= 2:
            formulas.extend(self._generate_percentage_formulas(worksheet))
        
        # Generate running totals for first numeric column
        first_numeric_col = self._find_first_numeric_column(worksheet)
        if first_numeric_col:
            formulas.extend(self._generate_running_total_formulas(worksheet, first_numeric_col))
        
        return formulas
    
    def create_formula_from_spec(self, spec: FormulaSpec) -> str:
        """
        Create Excel formula from specification.
        
        Args:
            spec: Formula specification
            
        Returns:
            str: Excel formula string
        """
        formula = spec.formula
        
        # Add error handling if specified
        if spec.error_handling and not formula.startswith('=IFERROR'):
            if spec.error_handling == "IFERROR":
                formula = f'=IFERROR({formula.lstrip("=")},"")'
            elif spec.error_handling == "IFNA":
                formula = f'=IFNA({formula.lstrip("=")},"")'
        
        return formula
    
    def validate_formula(self, formula: str) -> Tuple[bool, Optional[str]]:
        """
        Validate Excel formula syntax.
        
        Args:
            formula: Formula to validate
            
        Returns:
            Tuple[bool, Optional[str]]: (is_valid, error_message)
        """
        if not formula.startswith('='):
            return False, "Formula must start with '='"
        
        # Check for balanced parentheses
        if formula.count('(') != formula.count(')'):
            return False, "Unbalanced parentheses in formula"
        
        # Check for valid function names
        function_pattern = r'[A-Z]+\('
        functions = re.findall(function_pattern, formula)
        
        valid_functions = {
            'SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN',
            'IF', 'VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH',
            'CONCATENATE', 'LEFT', 'RIGHT', 'MID', 'LEN',
            'UPPER', 'LOWER', 'PROPER', 'TRIM',
            'DATE', 'TODAY', 'NOW', 'YEAR', 'MONTH', 'DAY',
            'IFERROR', 'IFNA', 'ISBLANK', 'ISNUMBER', 'ISTEXT'
        }
        
        for func in functions:
            func_name = func.rstrip('(')
            if func_name not in valid_functions:
                return False, f"Unknown function: {func_name}"
        
        return True, None
    
    def _analyze_column_type(self, worksheet: Worksheet, col_num: int) -> str:
        """Analyze the data type of a column."""
        sample_values = []
        
        # Sample first few non-empty cells
        for row_num in range(2, min(worksheet.max_row + 1, 12)):
            cell_value = worksheet.cell(row_num, col_num).value
            if cell_value is not None:
                sample_values.append(str(cell_value))
        
        if not sample_values:
            return 'text'
        
        # Check for numeric patterns
        numeric_count = 0
        currency_count = 0
        date_count = 0
        
        for value in sample_values:
            # Check for currency
            if re.match(r'^\$?[\d,]+\.?\d*$', value.replace(' ', '')):
                currency_count += 1
            # Check for numbers
            elif re.match(r'^[\d,]+\.?\d*$', value.replace(' ', '')):
                numeric_count += 1
            # Check for dates
            elif re.match(r'\d{1,2}[/-]\d{1,2}[/-]\d{2,4}', value):
                date_count += 1
        
        total_samples = len(sample_values)
        
        if currency_count / total_samples > 0.7:
            return 'currency'
        elif numeric_count / total_samples > 0.7:
            return 'number'
        elif date_count / total_samples > 0.7:
            return 'date'
        else:
            return 'text'
    
    def _generate_percentage_formulas(self, worksheet: Worksheet) -> List[FormulaSpec]:
        """Generate percentage change formulas."""
        formulas = []
        
        # Look for columns that might represent periods (like months, quarters)
        for col_num in range(2, worksheet.max_column + 1):
            if self._analyze_column_type(worksheet, col_num) in ['number', 'currency']:
                prev_col = col_num - 1
                if self._analyze_column_type(worksheet, prev_col) in ['number', 'currency']:
                    
                    # Generate percentage change formula
                    current_col = get_column_letter(col_num)
                    prev_col_letter = get_column_letter(prev_col)
                    
                    for row_num in range(2, min(worksheet.max_row + 1, 12)):
                        pct_cell = f"{get_column_letter(worksheet.max_column + 1)}{row_num}"
                        current_cell = f"{current_col}{row_num}"
                        prev_cell = f"{prev_col_letter}{row_num}"
                        
                        formula = f"=IF(AND({prev_cell}<>0,{current_cell}<>\"\"),({current_cell}-{prev_cell})/{prev_cell},\"\")"
                        
                        formulas.append(FormulaSpec(
                            cell=pct_cell,
                            formula=formula,
                            description="Percentage change from previous period",
                            data_type="percentage",
                            error_handling="IF",
                            dependencies=[current_cell, prev_cell]
                        ))
                    
                    break  # Only do this for first pair found
        
        return formulas
    
    def _generate_running_total_formulas(self, worksheet: Worksheet, col_num: int) -> List[FormulaSpec]:
        """Generate running total formulas for a column."""
        formulas = []
        column_letter = get_column_letter(col_num)
        
        # Add running total in next available column
        running_total_col = get_column_letter(worksheet.max_column + 1)
        
        for row_num in range(2, min(worksheet.max_row + 1, 12)):
            rt_cell = f"{running_total_col}{row_num}"
            
            if row_num == 2:
                # First row is just the value itself
                formula = f"={column_letter}{row_num}"
            else:
                # Subsequent rows add to previous running total
                formula = f"={running_total_col}{row_num-1}+{column_letter}{row_num}"
            
            formulas.append(FormulaSpec(
                cell=rt_cell,
                formula=formula,
                description="Running total",
                data_type="number",
                error_handling="",
                dependencies=[f"{column_letter}{row_num}"]
            ))
        
        return formulas
    
    def _find_first_numeric_column(self, worksheet: Worksheet) -> Optional[int]:
        """Find the first numeric column in the worksheet."""
        for col_num in range(1, worksheet.max_column + 1):
            if self._analyze_column_type(worksheet, col_num) in ['number', 'currency']:
                return col_num
        return None
    
    def generate_summary_formulas(self, worksheet: Worksheet, 
                                summary_row: int) -> List[FormulaSpec]:
        """
        Generate summary formulas for the bottom of a data table.
        
        Args:
            worksheet: Target worksheet
            summary_row: Row number for summary formulas
            
        Returns:
            List[FormulaSpec]: Summary formula specifications
        """
        formulas = []
        
        for col_num in range(1, worksheet.max_column + 1):
            column_type = self._analyze_column_type(worksheet, col_num)
            column_letter = get_column_letter(col_num)
            
            if column_type in ['number', 'currency']:
                # Add sum formula
                data_range = f"{column_letter}2:{column_letter}{summary_row-1}"
                
                formulas.append(FormulaSpec(
                    cell=f"{column_letter}{summary_row}",
                    formula=f"=SUM({data_range})",
                    description=f"Total for {worksheet.cell(1, col_num).value or 'Column'}",
                    data_type=column_type,
                    error_handling="IFERROR",
                    dependencies=[data_range]
                ))
        
        return formulas
    
    def create_lookup_formulas(self, lookup_table_range: str, 
                             lookup_column: int, return_column: int) -> FormulaSpec:
        """
        Create VLOOKUP formula for data relationships.
        
        Args:
            lookup_table_range: Range containing the lookup table
            lookup_column: Column number to lookup
            return_column: Column number to return
            
        Returns:
            FormulaSpec: VLOOKUP formula specification
        """
        formula = f"=VLOOKUP(A2,{lookup_table_range},{return_column},FALSE)"
        
        return FormulaSpec(
            cell="",  # Will be set when applied
            formula=formula,
            description=f"Lookup value from column {return_column}",
            data_type="text",
            error_handling="IFERROR",
            dependencies=[lookup_table_range]
        )
    
    def get_formula_suggestions(self, data_type: str, context: str = "") -> List[Dict[str, str]]:
        """
        Get formula suggestions based on data type and context.
        
        Args:
            data_type: Type of data (number, currency, date, text)
            context: Additional context about the data
            
        Returns:
            List[Dict[str, str]]: List of formula suggestions
        """
        suggestions = []
        
        for template_name, template_info in self.formula_templates.items():
            if data_type in template_info['data_types']:
                suggestions.append({
                    'name': template_name,
                    'pattern': template_info['pattern'],
                    'description': template_info['description']
                })
        
        return suggestions