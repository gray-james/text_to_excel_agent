"""
Optimized prompt templates for the Text to Excel Agent.

This module contains carefully crafted prompts for different types of content analysis
and Excel generation tasks, optimized for Claude's capabilities and token efficiency.
"""

from typing import Dict, Any, Optional, List
from enum import Enum


class PromptType(Enum):
    """Types of prompts available."""
    CONTENT_ANALYSIS = "content_analysis"
    STRUCTURE_DETECTION = "structure_detection"
    DATA_EXTRACTION = "data_extraction"
    EXCEL_PLANNING = "excel_planning"
    FORMULA_GENERATION = "formula_generation"
    CHART_RECOMMENDATION = "chart_recommendation"


class PromptTemplates:
    """
    Collection of optimized prompt templates for various text-to-excel tasks.
    
    These prompts are designed to:
    - Minimize token usage while maximizing output quality
    - Provide consistent, structured responses
    - Handle edge cases and ambiguous inputs
    - Generate actionable Excel specifications
    """
    
    # System prompts for different contexts
    SYSTEM_PROMPTS = {
        "content_analyst": """You are an expert data analyst specializing in converting unstructured text into structured Excel formats. Your task is to analyze text content and identify the optimal way to organize it into spreadsheet format.

Key principles:
- Identify data patterns, relationships, and hierarchies
- Suggest appropriate Excel structures (tables, charts, formulas)
- Consider the end user's likely needs and use cases
- Prioritize clarity and usability over complexity
- Provide specific, actionable recommendations

Always respond with structured JSON output as specified in the user prompt.""",
        
        "excel_architect": """You are an Excel architecture specialist who designs sophisticated spreadsheet solutions. You understand advanced Excel features including formulas, pivot tables, charts, conditional formatting, and data validation.

Your expertise includes:
- Multi-worksheet design and organization
- Formula optimization and error handling
- Chart selection and configuration
- Conditional formatting rules
- Data validation and input controls
- Professional styling and formatting

Provide detailed, implementable Excel specifications in the requested format.""",
        
        "data_extractor": """You are a data extraction expert who identifies and structures information from unstructured text. You excel at recognizing patterns, relationships, and implicit data structures.

Focus on:
- Identifying entities, attributes, and relationships
- Detecting numerical data, dates, and categories
- Recognizing hierarchical structures and groupings
- Extracting key-value pairs and tabular data
- Handling ambiguous or incomplete information

Output clean, structured data ready for Excel import."""
    }
    
    @classmethod
    def get_content_analysis_prompt(cls, text: str, template_type: str = "auto") -> str:
        """
        Generate prompt for analyzing content structure and recommending Excel layout.
        
        Args:
            text: Text content to analyze
            template_type: Preferred template type (auto, financial, project, data, report)
            
        Returns:
            str: Formatted prompt for content analysis
        """
        return f"""Analyze the following text content and determine the optimal Excel structure for organizing this information.

TEXT CONTENT:
{text}

TEMPLATE PREFERENCE: {template_type}

Please provide a comprehensive analysis in the following JSON format:

{{
    "content_type": "string (e.g., 'financial_data', 'project_plan', 'survey_results', 'inventory_list')",
    "confidence": "number (0-1, confidence in analysis)",
    "recommended_template": "string (financial, project, data, report, or custom)",
    "data_patterns": [
        {{
            "pattern_type": "string (e.g., 'tabular', 'hierarchical', 'time_series', 'key_value')",
            "description": "string",
            "examples": ["string", "string"],
            "frequency": "number (how often this pattern appears)"
        }}
    ],
    "entities": [
        {{
            "name": "string",
            "type": "string (e.g., 'person', 'date', 'amount', 'category')",
            "examples": ["string", "string"],
            "data_type": "string (text, number, date, boolean)"
        }}
    ],
    "relationships": [
        {{
            "source": "string (entity name)",
            "target": "string (entity name)",
            "relationship_type": "string (e.g., 'one_to_many', 'hierarchical', 'temporal')",
            "description": "string"
        }}
    ],
    "excel_structure": {{
        "worksheets": [
            {{
                "name": "string",
                "purpose": "string",
                "data_type": "string (main_data, summary, charts, lookup)",
                "estimated_rows": "number",
                "estimated_columns": "number"
            }}
        ],
        "key_columns": [
            {{
                "name": "string",
                "data_type": "string",
                "description": "string",
                "is_primary_key": "boolean",
                "validation_rules": ["string"]
            }}
        ]
    }},
    "recommended_features": {{
        "formulas": ["string (formula descriptions)"],
        "charts": ["string (chart types and purposes)"],
        "conditional_formatting": ["string (formatting rules)"],
        "data_validation": ["string (validation rules)"],
        "pivot_tables": ["string (pivot table suggestions)"]
    }},
    "complexity_score": "number (1-10, where 1 is simple table, 10 is complex multi-sheet workbook)",
    "processing_notes": ["string (any challenges or assumptions made)"]
}}

Focus on practical, implementable recommendations that will create a useful Excel file for the end user."""
    
    @classmethod
    def get_data_extraction_prompt(cls, text: str, target_structure: Dict[str, Any]) -> str:
        """
        Generate prompt for extracting structured data from text.
        
        Args:
            text: Text content to extract data from
            target_structure: Expected structure for the extracted data
            
        Returns:
            str: Formatted prompt for data extraction
        """
        return f"""Extract structured data from the following text content according to the specified target structure.

TEXT CONTENT:
{text}

TARGET STRUCTURE:
{target_structure}

Extract all relevant data and organize it according to the target structure. Handle missing or ambiguous data gracefully by using null values or reasonable defaults.

Provide the extracted data in the following JSON format:

{{
    "extracted_data": {{
        "rows": [
            {{
                "column_name": "value",
                "column_name": "value"
            }}
        ]
    }},
    "metadata": {{
        "total_rows": "number",
        "extraction_confidence": "number (0-1)",
        "missing_fields": ["string (field names with missing data)"],
        "assumptions_made": ["string (any assumptions or interpretations)"],
        "data_quality_issues": ["string (any quality concerns)"]
    }},
    "column_info": [
        {{
            "name": "string",
            "data_type": "string",
            "sample_values": ["string", "string"],
            "null_count": "number",
            "unique_count": "number"
        }}
    ]
}}

Be thorough but efficient. If data is ambiguous, make reasonable interpretations and note them in the assumptions."""
    
    @classmethod
    def get_excel_planning_prompt(cls, analysis_result: Dict[str, Any], 
                                format_level: str = "advanced") -> str:
        """
        Generate prompt for creating detailed Excel implementation plan.
        
        Args:
            analysis_result: Result from content analysis
            format_level: Formatting level (basic, advanced, enterprise)
            
        Returns:
            str: Formatted prompt for Excel planning
        """
        return f"""Based on the content analysis results, create a detailed implementation plan for generating an Excel workbook.

CONTENT ANALYSIS:
{analysis_result}

FORMAT LEVEL: {format_level}

Create a comprehensive Excel implementation plan in the following JSON format:

{{
    "workbook_design": {{
        "name": "string (suggested workbook name)",
        "description": "string",
        "worksheets": [
            {{
                "name": "string",
                "tab_color": "string (hex color)",
                "purpose": "string",
                "layout": {{
                    "header_row": "number",
                    "data_start_row": "number",
                    "freeze_panes": "string (e.g., 'A2')",
                    "print_area": "string (e.g., 'A1:G100')"
                }},
                "columns": [
                    {{
                        "name": "string",
                        "width": "number",
                        "data_type": "string",
                        "format": "string (Excel format code)",
                        "formula": "string (if calculated column)",
                        "validation": {{
                            "type": "string",
                            "criteria": "string",
                            "error_message": "string"
                        }}
                    }}
                ],
                "styling": {{
                    "header_style": {{
                        "font": "string",
                        "font_size": "number",
                        "bold": "boolean",
                        "background_color": "string",
                        "text_color": "string"
                    }},
                    "data_style": {{
                        "font": "string",
                        "font_size": "number",
                        "alternating_rows": "boolean"
                    }}
                }},
                "conditional_formatting": [
                    {{
                        "range": "string",
                        "condition": "string",
                        "format": {{
                            "background_color": "string",
                            "text_color": "string",
                            "bold": "boolean"
                        }}
                    }}
                ]
            }}
        ]
    }},
    "formulas": [
        {{
            "worksheet": "string",
            "cell": "string",
            "formula": "string",
            "description": "string",
            "dependencies": ["string (cell references)"]
        }}
    ],
    "charts": [
        {{
            "worksheet": "string",
            "type": "string (column, line, pie, scatter, etc.)",
            "title": "string",
            "data_range": "string",
            "position": {{
                "top_left_cell": "string",
                "width": "number",
                "height": "number"
            }},
            "styling": {{
                "color_scheme": "string",
                "show_legend": "boolean",
                "show_data_labels": "boolean"
            }}
        }}
    ],
    "named_ranges": [
        {{
            "name": "string",
            "range": "string",
            "description": "string"
        }}
    ],
    "protection": {{
        "protect_workbook": "boolean",
        "protect_worksheets": ["string (worksheet names)"],
        "allow_editing_ranges": ["string (ranges users can edit)"]
    }},
    "implementation_order": [
        "string (step-by-step implementation order)"
    ],
    "estimated_complexity": {{
        "time_estimate_minutes": "number",
        "difficulty_level": "string (low, medium, high)",
        "required_features": ["string (Excel features needed)"]
    }}
}}

Ensure the plan is detailed enough for automated implementation while being practical and user-friendly."""
    
    @classmethod
    def get_formula_generation_prompt(cls, requirement: str, context: Dict[str, Any]) -> str:
        """
        Generate prompt for creating Excel formulas.
        
        Args:
            requirement: Description of what the formula should do
            context: Context information (column names, data types, etc.)
            
        Returns:
            str: Formatted prompt for formula generation
        """
        return f"""Generate Excel formulas based on the following requirement and context.

REQUIREMENT:
{requirement}

CONTEXT:
{context}

Generate appropriate Excel formulas in the following JSON format:

{{
    "formulas": [
        {{
            "cell": "string (target cell reference)",
            "formula": "string (Excel formula)",
            "description": "string (what the formula does)",
            "data_type": "string (number, text, date, boolean)",
            "error_handling": "string (how errors are handled)",
            "dependencies": ["string (cells or ranges this formula depends on)"],
            "validation": {{
                "expected_result_type": "string",
                "test_cases": [
                    {{
                        "input": "string (sample input)",
                        "expected_output": "string (expected result)"
                    }}
                ]
            }}
        }}
    ],
    "helper_formulas": [
        {{
            "purpose": "string",
            "formula": "string",
            "description": "string"
        }}
    ],
    "named_ranges_needed": [
        {{
            "name": "string",
            "range": "string",
            "purpose": "string"
        }}
    ],
    "notes": ["string (implementation notes or warnings)"]
}}

Focus on robust, efficient formulas that handle edge cases and provide clear error messages."""
    
    @classmethod
    def get_chart_recommendation_prompt(cls, data_description: Dict[str, Any]) -> str:
        """
        Generate prompt for recommending charts and visualizations.
        
        Args:
            data_description: Description of the data to visualize
            
        Returns:
            str: Formatted prompt for chart recommendations
        """
        return f"""Recommend appropriate charts and visualizations for the following data.

DATA DESCRIPTION:
{data_description}

Provide chart recommendations in the following JSON format:

{{
    "recommended_charts": [
        {{
            "chart_type": "string (column, line, pie, scatter, bar, area, etc.)",
            "title": "string",
            "description": "string (why this chart is recommended)",
            "data_series": [
                {{
                    "name": "string",
                    "data_range": "string",
                    "chart_type": "string (if mixed chart)"
                }}
            ],
            "axes": {{
                "x_axis": {{
                    "title": "string",
                    "data_type": "string",
                    "format": "string"
                }},
                "y_axis": {{
                    "title": "string",
                    "data_type": "string",
                    "format": "string"
                }}
            }},
            "styling": {{
                "color_scheme": "string",
                "show_legend": "boolean",
                "show_data_labels": "boolean",
                "show_gridlines": "boolean"
            }},
            "position": {{
                "worksheet": "string",
                "anchor_cell": "string",
                "width": "number",
                "height": "number"
            }},
            "priority": "number (1-10, higher is more important)",
            "use_case": "string (when this chart would be most useful)"
        }}
    ],
    "dashboard_layout": {{
        "suggested_arrangement": "string",
        "key_insights": ["string (insights the charts should highlight)"],
        "interactivity": ["string (suggested interactive features)"]
    }},
    "alternative_visualizations": [
        {{
            "type": "string",
            "description": "string",
            "when_to_use": "string"
        }}
    ]
}}

Prioritize charts that provide clear insights and are appropriate for the data types and business context."""
    
    @classmethod
    def get_system_prompt(cls, prompt_type: PromptType) -> str:
        """
        Get the appropriate system prompt for a given prompt type.
        
        Args:
            prompt_type: Type of prompt being used
            
        Returns:
            str: System prompt
        """
        if prompt_type in [PromptType.CONTENT_ANALYSIS, PromptType.STRUCTURE_DETECTION]:
            return cls.SYSTEM_PROMPTS["content_analyst"]
        elif prompt_type in [PromptType.EXCEL_PLANNING, PromptType.FORMULA_GENERATION, 
                           PromptType.CHART_RECOMMENDATION]:
            return cls.SYSTEM_PROMPTS["excel_architect"]
        elif prompt_type == PromptType.DATA_EXTRACTION:
            return cls.SYSTEM_PROMPTS["data_extractor"]
        else:
            return cls.SYSTEM_PROMPTS["content_analyst"]
    
    @classmethod
    def optimize_prompt_for_model(cls, prompt: str, model_name: str) -> str:
        """
        Optimize prompt based on the specific model being used.
        
        Args:
            prompt: Original prompt
            model_name: Name of the model (e.g., claude-3-5-sonnet-20241022)
            
        Returns:
            str: Optimized prompt
        """
        # Model-specific optimizations
        if "haiku" in model_name.lower():
            # For Haiku, be more concise and direct
            optimized = prompt.replace("comprehensive", "concise")
            optimized = optimized.replace("detailed", "brief")
            return optimized
        elif "opus" in model_name.lower():
            # For Opus, can be more detailed and complex
            return prompt + "\n\nProvide additional insights and edge case considerations where relevant."
        else:
            # Sonnet and other models - use as-is
            return prompt
    
    @classmethod
    def create_custom_prompt(cls, task_description: str, input_data: str, 
                           output_format: Dict[str, Any]) -> str:
        """
        Create a custom prompt for specific tasks not covered by templates.
        
        Args:
            task_description: Description of the task to perform
            input_data: Input data or context
            output_format: Expected output format specification
            
        Returns:
            str: Custom formatted prompt
        """
        return f"""Perform the following task with the provided input data.

TASK DESCRIPTION:
{task_description}

INPUT DATA:
{input_data}

EXPECTED OUTPUT FORMAT:
{output_format}

Please complete the task according to the specifications and provide the result in the exact format requested. If any part of the task is unclear or the input data is insufficient, note this in your response and provide the best possible result with appropriate assumptions."""