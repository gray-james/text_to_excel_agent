"""
Response parser for LLM outputs in the Text to Excel Agent.

This module handles parsing and validation of structured responses from Claude,
converting them into usable data structures for Excel generation.
"""

import json
import re
from typing import Dict, Any, List, Optional, Union, Tuple
from dataclasses import dataclass, field
from enum import Enum
import logging

from ..utils.exceptions import LLMError, ValidationError
from ..utils.logger import get_logger


class AnalysisType(Enum):
    """Types of analysis results."""
    CONTENT_ANALYSIS = "content_analysis"
    DATA_EXTRACTION = "data_extraction"
    EXCEL_PLANNING = "excel_planning"
    FORMULA_GENERATION = "formula_generation"
    CHART_RECOMMENDATION = "chart_recommendation"


@dataclass
class DataPattern:
    """Represents a detected data pattern."""
    pattern_type: str
    description: str
    examples: List[str]
    frequency: float
    confidence: float = 0.0


@dataclass
class Entity:
    """Represents an identified entity in the content."""
    name: str
    entity_type: str
    examples: List[str]
    data_type: str
    confidence: float = 0.0


@dataclass
class Relationship:
    """Represents a relationship between entities."""
    source: str
    target: str
    relationship_type: str
    description: str
    confidence: float = 0.0


@dataclass
class WorksheetSpec:
    """Specification for an Excel worksheet."""
    name: str
    purpose: str
    data_type: str
    estimated_rows: int
    estimated_columns: int
    tab_color: Optional[str] = None
    layout: Dict[str, Any] = field(default_factory=dict)
    columns: List[Dict[str, Any]] = field(default_factory=list)
    styling: Dict[str, Any] = field(default_factory=dict)
    conditional_formatting: List[Dict[str, Any]] = field(default_factory=list)


@dataclass
class FormulaSpec:
    """Specification for an Excel formula."""
    cell: str
    formula: str
    description: str
    data_type: str
    error_handling: str
    dependencies: List[str]
    worksheet: Optional[str] = None
    validation: Dict[str, Any] = field(default_factory=dict)


@dataclass
class ChartSpec:
    """Specification for an Excel chart."""
    chart_type: str
    title: str
    description: str
    data_series: List[Dict[str, Any]]
    axes: Dict[str, Any]
    styling: Dict[str, Any]
    position: Dict[str, Any]
    priority: int
    use_case: str


@dataclass
class AnalysisResult:
    """Complete analysis result from LLM processing."""
    analysis_type: AnalysisType
    content_type: str
    confidence: float
    recommended_template: str
    
    # Content analysis results
    data_patterns: List[DataPattern] = field(default_factory=list)
    entities: List[Entity] = field(default_factory=list)
    relationships: List[Relationship] = field(default_factory=list)
    
    # Excel structure
    worksheets: List[WorksheetSpec] = field(default_factory=list)
    formulas: List[FormulaSpec] = field(default_factory=list)
    charts: List[ChartSpec] = field(default_factory=list)
    
    # Additional features
    recommended_features: Dict[str, List[str]] = field(default_factory=dict)
    named_ranges: List[Dict[str, Any]] = field(default_factory=list)
    protection: Dict[str, Any] = field(default_factory=dict)
    
    # Metadata
    complexity_score: int = 1
    processing_notes: List[str] = field(default_factory=list)
    implementation_order: List[str] = field(default_factory=list)
    estimated_complexity: Dict[str, Any] = field(default_factory=dict)
    
    # Raw data for data extraction
    extracted_data: Dict[str, Any] = field(default_factory=dict)
    metadata: Dict[str, Any] = field(default_factory=dict)
    column_info: List[Dict[str, Any]] = field(default_factory=list)


class ResponseParser:
    """
    Parser for structured LLM responses with validation and error handling.
    
    This class handles parsing JSON responses from Claude and converting them
    into structured data objects that can be used by the Excel generation engine.
    """
    
    def __init__(self):
        """Initialize the response parser."""
        self.logger = get_logger(__name__)
        
        # Regex patterns for extracting JSON from responses
        self.json_patterns = [
            r'```json\s*(\{.*?\})\s*```',  # JSON in code blocks
            r'```\s*(\{.*?\})\s*```',      # JSON in generic code blocks
            r'(\{.*\})',                   # Raw JSON
        ]
    
    def parse_content_analysis(self, response_text: str) -> AnalysisResult:
        """
        Parse content analysis response from Claude.
        
        Args:
            response_text: Raw response text from Claude
            
        Returns:
            AnalysisResult: Parsed and validated analysis result
            
        Raises:
            LLMError: If response cannot be parsed or is invalid
        """
        try:
            # Extract JSON from response
            json_data = self._extract_json(response_text)
            
            # Validate required fields
            self._validate_content_analysis_fields(json_data)
            
            # Create analysis result
            result = AnalysisResult(
                analysis_type=AnalysisType.CONTENT_ANALYSIS,
                content_type=json_data.get("content_type", "unknown"),
                confidence=float(json_data.get("confidence", 0.0)),
                recommended_template=json_data.get("recommended_template", "auto")
            )
            
            # Parse data patterns
            for pattern_data in json_data.get("data_patterns", []):
                pattern = DataPattern(
                    pattern_type=pattern_data.get("pattern_type", ""),
                    description=pattern_data.get("description", ""),
                    examples=pattern_data.get("examples", []),
                    frequency=float(pattern_data.get("frequency", 0.0))
                )
                result.data_patterns.append(pattern)
            
            # Parse entities
            for entity_data in json_data.get("entities", []):
                entity = Entity(
                    name=entity_data.get("name", ""),
                    entity_type=entity_data.get("type", ""),
                    examples=entity_data.get("examples", []),
                    data_type=entity_data.get("data_type", "text")
                )
                result.entities.append(entity)
            
            # Parse relationships
            for rel_data in json_data.get("relationships", []):
                relationship = Relationship(
                    source=rel_data.get("source", ""),
                    target=rel_data.get("target", ""),
                    relationship_type=rel_data.get("relationship_type", ""),
                    description=rel_data.get("description", "")
                )
                result.relationships.append(relationship)
            
            # Parse Excel structure
            excel_structure = json_data.get("excel_structure", {})
            for ws_data in excel_structure.get("worksheets", []):
                worksheet = WorksheetSpec(
                    name=ws_data.get("name", "Sheet1"),
                    purpose=ws_data.get("purpose", ""),
                    data_type=ws_data.get("data_type", "main_data"),
                    estimated_rows=int(ws_data.get("estimated_rows", 100)),
                    estimated_columns=int(ws_data.get("estimated_columns", 5))
                )
                result.worksheets.append(worksheet)
            
            # Parse recommended features
            result.recommended_features = json_data.get("recommended_features", {})
            
            # Parse metadata
            result.complexity_score = int(json_data.get("complexity_score", 1))
            result.processing_notes = json_data.get("processing_notes", [])
            
            self.logger.info(f"Successfully parsed content analysis: {result.content_type}")
            return result
            
        except Exception as e:
            raise LLMError(f"Failed to parse content analysis response: {e}")
    
    def parse_data_extraction(self, response_text: str) -> AnalysisResult:
        """
        Parse data extraction response from Claude.
        
        Args:
            response_text: Raw response text from Claude
            
        Returns:
            AnalysisResult: Parsed extraction result
        """
        try:
            json_data = self._extract_json(response_text)
            
            result = AnalysisResult(
                analysis_type=AnalysisType.DATA_EXTRACTION,
                content_type="extracted_data",
                confidence=float(json_data.get("metadata", {}).get("extraction_confidence", 0.0)),
                recommended_template="data"
            )
            
            # Store extracted data
            result.extracted_data = json_data.get("extracted_data", {})
            result.metadata = json_data.get("metadata", {})
            result.column_info = json_data.get("column_info", [])
            
            self.logger.info(f"Successfully parsed data extraction: {len(result.extracted_data.get('rows', []))} rows")
            return result
            
        except Exception as e:
            raise LLMError(f"Failed to parse data extraction response: {e}")
    
    def parse_excel_planning(self, response_text: str) -> AnalysisResult:
        """
        Parse Excel planning response from Claude.
        
        Args:
            response_text: Raw response text from Claude
            
        Returns:
            AnalysisResult: Parsed planning result
        """
        try:
            json_data = self._extract_json(response_text)
            
            result = AnalysisResult(
                analysis_type=AnalysisType.EXCEL_PLANNING,
                content_type="excel_plan",
                confidence=1.0,  # Planning responses are typically complete
                recommended_template="custom"
            )
            
            # Parse workbook design
            workbook_design = json_data.get("workbook_design", {})
            for ws_data in workbook_design.get("worksheets", []):
                worksheet = WorksheetSpec(
                    name=ws_data.get("name", "Sheet1"),
                    purpose=ws_data.get("purpose", ""),
                    data_type="main_data",
                    estimated_rows=100,  # Will be updated during implementation
                    estimated_columns=len(ws_data.get("columns", [])),
                    tab_color=ws_data.get("tab_color"),
                    layout=ws_data.get("layout", {}),
                    columns=ws_data.get("columns", []),
                    styling=ws_data.get("styling", {}),
                    conditional_formatting=ws_data.get("conditional_formatting", [])
                )
                result.worksheets.append(worksheet)
            
            # Parse formulas
            for formula_data in json_data.get("formulas", []):
                formula = FormulaSpec(
                    cell=formula_data.get("cell", "A1"),
                    formula=formula_data.get("formula", ""),
                    description=formula_data.get("description", ""),
                    data_type="number",  # Default
                    error_handling="",
                    dependencies=formula_data.get("dependencies", []),
                    worksheet=formula_data.get("worksheet"),
                    validation=formula_data.get("validation", {})
                )
                result.formulas.append(formula)
            
            # Parse charts
            for chart_data in json_data.get("charts", []):
                chart = ChartSpec(
                    chart_type=chart_data.get("type", "column"),
                    title=chart_data.get("title", ""),
                    description="",
                    data_series=[],
                    axes={},
                    styling=chart_data.get("styling", {}),
                    position=chart_data.get("position", {}),
                    priority=1,
                    use_case=""
                )
                result.charts.append(chart)
            
            # Parse additional elements
            result.named_ranges = json_data.get("named_ranges", [])
            result.protection = json_data.get("protection", {})
            result.implementation_order = json_data.get("implementation_order", [])
            result.estimated_complexity = json_data.get("estimated_complexity", {})
            
            self.logger.info(f"Successfully parsed Excel planning: {len(result.worksheets)} worksheets")
            return result
            
        except Exception as e:
            raise LLMError(f"Failed to parse Excel planning response: {e}")
    
    def parse_formula_generation(self, response_text: str) -> AnalysisResult:
        """
        Parse formula generation response from Claude.
        
        Args:
            response_text: Raw response text from Claude
            
        Returns:
            AnalysisResult: Parsed formula result
        """
        try:
            json_data = self._extract_json(response_text)
            
            result = AnalysisResult(
                analysis_type=AnalysisType.FORMULA_GENERATION,
                content_type="formulas",
                confidence=1.0,
                recommended_template="custom"
            )
            
            # Parse formulas
            for formula_data in json_data.get("formulas", []):
                formula = FormulaSpec(
                    cell=formula_data.get("cell", "A1"),
                    formula=formula_data.get("formula", ""),
                    description=formula_data.get("description", ""),
                    data_type=formula_data.get("data_type", "number"),
                    error_handling=formula_data.get("error_handling", ""),
                    dependencies=formula_data.get("dependencies", []),
                    validation=formula_data.get("validation", {})
                )
                result.formulas.append(formula)
            
            # Parse helper formulas
            for helper_data in json_data.get("helper_formulas", []):
                formula = FormulaSpec(
                    cell="",  # Helper formulas don't have specific cells
                    formula=helper_data.get("formula", ""),
                    description=helper_data.get("description", ""),
                    data_type="helper",
                    error_handling="",
                    dependencies=[]
                )
                result.formulas.append(formula)
            
            result.named_ranges = json_data.get("named_ranges_needed", [])
            result.processing_notes = json_data.get("notes", [])
            
            self.logger.info(f"Successfully parsed formula generation: {len(result.formulas)} formulas")
            return result
            
        except Exception as e:
            raise LLMError(f"Failed to parse formula generation response: {e}")
    
    def parse_chart_recommendation(self, response_text: str) -> AnalysisResult:
        """
        Parse chart recommendation response from Claude.
        
        Args:
            response_text: Raw response text from Claude
            
        Returns:
            AnalysisResult: Parsed chart recommendations
        """
        try:
            json_data = self._extract_json(response_text)
            
            result = AnalysisResult(
                analysis_type=AnalysisType.CHART_RECOMMENDATION,
                content_type="chart_recommendations",
                confidence=1.0,
                recommended_template="custom"
            )
            
            # Parse recommended charts
            for chart_data in json_data.get("recommended_charts", []):
                chart = ChartSpec(
                    chart_type=chart_data.get("chart_type", "column"),
                    title=chart_data.get("title", ""),
                    description=chart_data.get("description", ""),
                    data_series=chart_data.get("data_series", []),
                    axes=chart_data.get("axes", {}),
                    styling=chart_data.get("styling", {}),
                    position=chart_data.get("position", {}),
                    priority=int(chart_data.get("priority", 1)),
                    use_case=chart_data.get("use_case", "")
                )
                result.charts.append(chart)
            
            # Store dashboard layout info in metadata
            result.metadata = {
                "dashboard_layout": json_data.get("dashboard_layout", {}),
                "alternative_visualizations": json_data.get("alternative_visualizations", [])
            }
            
            self.logger.info(f"Successfully parsed chart recommendations: {len(result.charts)} charts")
            return result
            
        except Exception as e:
            raise LLMError(f"Failed to parse chart recommendation response: {e}")
    
    def _extract_json(self, response_text: str) -> Dict[str, Any]:
        """
        Extract JSON data from response text using various patterns.
        
        Args:
            response_text: Raw response text
            
        Returns:
            Dict[str, Any]: Parsed JSON data
            
        Raises:
            LLMError: If JSON cannot be extracted or parsed
        """
        # Try different patterns to extract JSON
        for pattern in self.json_patterns:
            matches = re.findall(pattern, response_text, re.DOTALL)
            for match in matches:
                try:
                    # Clean up the JSON string
                    json_str = match.strip()
                    
                    # Handle common formatting issues
                    json_str = self._clean_json_string(json_str)
                    
                    # Parse JSON
                    return json.loads(json_str)
                except json.JSONDecodeError:
                    continue
        
        # If no JSON patterns match, try to parse the entire response
        try:
            cleaned_response = self._clean_json_string(response_text.strip())
            return json.loads(cleaned_response)
        except json.JSONDecodeError:
            pass
        
        raise LLMError(f"Could not extract valid JSON from response: {response_text[:200]}...")
    
    def _clean_json_string(self, json_str: str) -> str:
        """
        Clean up JSON string to handle common formatting issues.
        
        Args:
            json_str: Raw JSON string
            
        Returns:
            str: Cleaned JSON string
        """
        # Remove leading/trailing whitespace
        json_str = json_str.strip()
        
        # Remove markdown formatting
        json_str = re.sub(r'^```json\s*', '', json_str)
        json_str = re.sub(r'^```\s*', '', json_str)
        json_str = re.sub(r'\s*```$', '', json_str)
        
        # Fix common JSON issues
        json_str = re.sub(r',\s*}', '}', json_str)  # Remove trailing commas in objects
        json_str = re.sub(r',\s*]', ']', json_str)  # Remove trailing commas in arrays
        
        return json_str
    
    def _validate_content_analysis_fields(self, json_data: Dict[str, Any]) -> None:
        """
        Validate that content analysis response has required fields.
        
        Args:
            json_data: Parsed JSON data
            
        Raises:
            ValidationError: If required fields are missing
        """
        required_fields = ["content_type", "confidence", "recommended_template"]
        
        for field in required_fields:
            if field not in json_data:
                raise ValidationError(f"Missing required field in content analysis: {field}")
        
        # Validate confidence is a number between 0 and 1
        confidence = json_data.get("confidence")
        if not isinstance(confidence, (int, float)) or not 0 <= confidence <= 1:
            raise ValidationError(f"Invalid confidence value: {confidence}. Must be between 0 and 1.")
    
    def validate_analysis_result(self, result: AnalysisResult) -> Tuple[bool, List[str]]:
        """
        Validate an analysis result for completeness and consistency.
        
        Args:
            result: Analysis result to validate
            
        Returns:
            Tuple[bool, List[str]]: (is_valid, list_of_errors)
        """
        errors = []
        
        # Basic validation
        if not result.content_type:
            errors.append("Content type is required")
        
        if not 0 <= result.confidence <= 1:
            errors.append(f"Invalid confidence: {result.confidence}")
        
        # Type-specific validation
        if result.analysis_type == AnalysisType.CONTENT_ANALYSIS:
            if not result.data_patterns and not result.entities:
                errors.append("Content analysis should have data patterns or entities")
        
        elif result.analysis_type == AnalysisType.DATA_EXTRACTION:
            if not result.extracted_data:
                errors.append("Data extraction should have extracted data")
        
        elif result.analysis_type == AnalysisType.EXCEL_PLANNING:
            if not result.worksheets:
                errors.append("Excel planning should have worksheet specifications")
        
        elif result.analysis_type == AnalysisType.FORMULA_GENERATION:
            if not result.formulas:
                errors.append("Formula generation should have formula specifications")
        
        elif result.analysis_type == AnalysisType.CHART_RECOMMENDATION:
            if not result.charts:
                errors.append("Chart recommendation should have chart specifications")
        
        return len(errors) == 0, errors
    
    def merge_analysis_results(self, results: List[AnalysisResult]) -> AnalysisResult:
        """
        Merge multiple analysis results into a single comprehensive result.
        
        Args:
            results: List of analysis results to merge
            
        Returns:
            AnalysisResult: Merged result
        """
        if not results:
            raise ValueError("Cannot merge empty list of results")
        
        # Use the first result as base
        merged = results[0]
        
        # Merge data from other results
        for result in results[1:]:
            merged.data_patterns.extend(result.data_patterns)
            merged.entities.extend(result.entities)
            merged.relationships.extend(result.relationships)
            merged.worksheets.extend(result.worksheets)
            merged.formulas.extend(result.formulas)
            merged.charts.extend(result.charts)
            merged.named_ranges.extend(result.named_ranges)
            merged.processing_notes.extend(result.processing_notes)
            merged.implementation_order.extend(result.implementation_order)
            
            # Merge dictionaries
            for key, value in result.recommended_features.items():
                if key in merged.recommended_features:
                    merged.recommended_features[key].extend(value)
                else:
                    merged.recommended_features[key] = value
            
            # Update metadata
            merged.metadata.update(result.metadata)
            merged.extracted_data.update(result.extracted_data)
            merged.column_info.extend(result.column_info)
        
        # Update confidence as average
        avg_confidence = sum(r.confidence for r in results) / len(results)
        merged.confidence = avg_confidence
        
        # Update complexity as maximum
        merged.complexity_score = max(r.complexity_score for r in results)
        
        return merged