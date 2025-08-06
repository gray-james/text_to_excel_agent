"""
Content analyzer for the Text to Excel Agent.

This module provides intelligent content analysis using both rule-based patterns
and LLM-powered analysis to detect data structures and recommend Excel layouts.
"""

import re
import json
from typing import Dict, Any, List, Optional, Tuple, Set
from dataclasses import dataclass
from collections import Counter, defaultdict
import logging

from ..core.config import Config
from ..llm.claude_client import ClaudeClient
from ..llm.prompt_templates import PromptTemplates, PromptType
from ..llm.response_parser import ResponseParser, AnalysisResult
from ..utils.exceptions import LLMError, ValidationError
from ..utils.logger import get_logger, PerformanceLogger
from ..utils.validators import validate_text_content, sanitize_text_content
from .data_detector import DataDetector
from .relationship_mapper import RelationshipMapper


@dataclass
class ContentMetrics:
    """Metrics about the content being analyzed."""
    total_characters: int
    total_words: int
    total_lines: int
    paragraph_count: int
    sentence_count: int
    numeric_values_count: int
    date_patterns_count: int
    table_like_structures: int
    list_structures: int
    key_value_pairs: int


class ContentAnalyzer:
    """
    Intelligent content analyzer that combines rule-based pattern detection
    with LLM-powered analysis to understand text structure and recommend
    optimal Excel layouts.
    
    Features:
    - Multi-stage analysis (quick patterns + deep LLM analysis)
    - Content type detection and classification
    - Structure pattern recognition
    - Excel layout recommendations
    - Performance optimization with caching
    """
    
    def __init__(self, config: Config):
        """
        Initialize the content analyzer.
        
        Args:
            config: Application configuration
        """
        self.config = config
        self.logger = get_logger(__name__)
        self.claude_client = ClaudeClient(config)
        self.response_parser = ResponseParser()
        self.data_detector = DataDetector()
        self.relationship_mapper = RelationshipMapper()
        
        # Compile regex patterns for performance
        self._compile_patterns()
        
        # Analysis cache
        self._analysis_cache = {}
    
    def _compile_patterns(self) -> None:
        """Compile regex patterns for efficient pattern matching."""
        self.patterns = {
            # Table-like structures
            'csv_like': re.compile(r'^[^,\n]+(?:,[^,\n]+)+$', re.MULTILINE),
            'pipe_table': re.compile(r'\|[^|\n]+\|', re.MULTILINE),
            'tab_separated': re.compile(r'^[^\t\n]+(?:\t[^\t\n]+)+$', re.MULTILINE),
            
            # List structures
            'bullet_list': re.compile(r'^\s*[-*•]\s+.+$', re.MULTILINE),
            'numbered_list': re.compile(r'^\s*\d+\.?\s+.+$', re.MULTILINE),
            'dash_list': re.compile(r'^\s*-\s+.+$', re.MULTILINE),
            
            # Key-value patterns
            'colon_kv': re.compile(r'^[^:\n]+:\s*[^:\n]+$', re.MULTILINE),
            'equals_kv': re.compile(r'^[^=\n]+=\s*[^=\n]+$', re.MULTILINE),
            'arrow_kv': re.compile(r'^[^->\n]+\s*->\s*[^->\n]+$', re.MULTILINE),
            
            # Numeric patterns
            'currency': re.compile(r'[$£€¥]\s*\d+(?:,\d{3})*(?:\.\d{2})?'),
            'percentage': re.compile(r'\d+(?:\.\d+)?%'),
            'decimal_numbers': re.compile(r'\b\d+\.\d+\b'),
            'integers': re.compile(r'\b\d+\b'),
            
            # Date patterns
            'date_slash': re.compile(r'\b\d{1,2}/\d{1,2}/\d{2,4}\b'),
            'date_dash': re.compile(r'\b\d{1,2}-\d{1,2}-\d{2,4}\b'),
            'date_dot': re.compile(r'\b\d{1,2}\.\d{1,2}\.\d{2,4}\b'),
            'date_text': re.compile(r'\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{2,4}\b', re.IGNORECASE),
            
            # Structural patterns
            'headers': re.compile(r'^#{1,6}\s+.+$', re.MULTILINE),  # Markdown headers
            'section_dividers': re.compile(r'^[-=]{3,}$', re.MULTILINE),
            'indented_blocks': re.compile(r'^\s{2,}.+$', re.MULTILINE),
            
            # Financial patterns
            'financial_terms': re.compile(r'\b(?:revenue|profit|loss|expense|cost|budget|forecast|actual|variance|ROI|EBITDA|margin)\b', re.IGNORECASE),
            'account_numbers': re.compile(r'\b\d{4,}\b'),
            
            # Project patterns
            'project_terms': re.compile(r'\b(?:task|milestone|deadline|deliverable|resource|timeline|phase|sprint|epic)\b', re.IGNORECASE),
            'priority_indicators': re.compile(r'\b(?:high|medium|low|critical|urgent|normal)\s+priority\b', re.IGNORECASE),
            
            # Contact/People patterns
            'email_addresses': re.compile(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b'),
            'phone_numbers': re.compile(r'\b(?:\+?1[-.\s]?)?\(?[0-9]{3}\)?[-.\s]?[0-9]{3}[-.\s]?[0-9]{4}\b'),
            'names': re.compile(r'\b[A-Z][a-z]+\s+[A-Z][a-z]+\b'),
        }
    
    def analyze_content(self, text: str, template_hint: str = "auto", 
                       use_llm: bool = True, use_cache: bool = True) -> AnalysisResult:
        """
        Perform comprehensive content analysis.
        
        Args:
            text: Text content to analyze
            template_hint: Hint about expected template type
            use_llm: Whether to use LLM for deep analysis
            use_cache: Whether to use cached results
            
        Returns:
            AnalysisResult: Comprehensive analysis result
            
        Raises:
            ValidationError: If content is invalid
            LLMError: If LLM analysis fails
        """
        with PerformanceLogger("Content analysis"):
            # Validate and sanitize input
            validate_text_content(text)
            sanitized_text = sanitize_text_content(text)
            
            # Check cache
            cache_key = self._generate_cache_key(sanitized_text, template_hint, use_llm)
            if use_cache and cache_key in self._analysis_cache:
                self.logger.debug("Using cached analysis result")
                return self._analysis_cache[cache_key]
            
            # Stage 1: Quick pattern-based analysis
            quick_analysis = self._quick_pattern_analysis(sanitized_text)
            
            # Stage 2: Deep LLM analysis (if enabled)
            if use_llm:
                llm_analysis = self._llm_deep_analysis(sanitized_text, template_hint, quick_analysis)
            else:
                llm_analysis = self._create_fallback_analysis(sanitized_text, quick_analysis)
            
            # Stage 3: Enhance with relationship mapping
            enhanced_analysis = self._enhance_with_relationships(llm_analysis, sanitized_text)
            
            # Cache result
            if use_cache:
                self._analysis_cache[cache_key] = enhanced_analysis
            
            self.logger.info(
                f"Content analysis complete: {enhanced_analysis.content_type} "
                f"(confidence: {enhanced_analysis.confidence:.2f})"
            )
            
            return enhanced_analysis
    
    def _quick_pattern_analysis(self, text: str) -> Dict[str, Any]:
        """
        Perform quick pattern-based analysis for initial insights.
        
        Args:
            text: Text to analyze
            
        Returns:
            Dict[str, Any]: Quick analysis results
        """
        metrics = self._calculate_content_metrics(text)
        patterns = self._detect_patterns(text)
        content_type = self._classify_content_type(patterns, text)
        
        return {
            "metrics": metrics,
            "patterns": patterns,
            "content_type": content_type,
            "confidence": self._calculate_pattern_confidence(patterns)
        }
    
    def _llm_deep_analysis(self, text: str, template_hint: str, 
                          quick_analysis: Dict[str, Any]) -> AnalysisResult:
        """
        Perform deep LLM-powered analysis.
        
        Args:
            text: Text to analyze
            template_hint: Template type hint
            quick_analysis: Results from quick analysis
            
        Returns:
            AnalysisResult: Deep analysis result
        """
        try:
            # Prepare prompt with context from quick analysis
            prompt = PromptTemplates.get_content_analysis_prompt(text, template_hint)
            system_prompt = PromptTemplates.get_system_prompt(PromptType.CONTENT_ANALYSIS)
            
            # Add quick analysis context to prompt
            context = f"\n\nQuick Analysis Context:\n{json.dumps(quick_analysis, indent=2)}"
            prompt += context
            
            # Generate response
            response = self.claude_client.generate_response(
                prompt=prompt,
                system_prompt=system_prompt,
                temperature=0.1,  # Low temperature for consistent analysis
                use_cache=True
            )
            
            # Parse response
            analysis_result = self.response_parser.parse_content_analysis(response.content)
            
            # Enhance with quick analysis data
            analysis_result.metadata.update({
                "quick_analysis": quick_analysis,
                "token_usage": response.token_usage.__dict__,
                "response_time": response.response_time
            })
            
            return analysis_result
            
        except Exception as e:
            self.logger.error(f"LLM analysis failed: {e}")
            # Fall back to pattern-based analysis
            return self._create_fallback_analysis(text, quick_analysis)
    
    def _create_fallback_analysis(self, text: str, quick_analysis: Dict[str, Any]) -> AnalysisResult:
        """
        Create analysis result using only pattern-based detection.
        
        Args:
            text: Original text
            quick_analysis: Quick analysis results
            
        Returns:
            AnalysisResult: Fallback analysis result
        """
        from ..llm.response_parser import AnalysisResult, AnalysisType, DataPattern, Entity
        
        result = AnalysisResult(
            analysis_type=AnalysisType.CONTENT_ANALYSIS,
            content_type=quick_analysis["content_type"],
            confidence=quick_analysis["confidence"],
            recommended_template=self._recommend_template(quick_analysis["content_type"])
        )
        
        # Convert patterns to data patterns
        for pattern_name, matches in quick_analysis["patterns"].items():
            if matches:
                pattern = DataPattern(
                    pattern_type=pattern_name,
                    description=f"Detected {len(matches)} instances of {pattern_name}",
                    examples=matches[:3],  # First 3 examples
                    frequency=len(matches) / len(text.split('\n')) if text.split('\n') else 0
                )
                result.data_patterns.append(pattern)
        
        # Create basic entities from detected data
        entities = self.data_detector.extract_entities(text)
        for entity_data in entities:
            entity = Entity(
                name=entity_data["name"],
                entity_type=entity_data["type"],
                examples=entity_data["examples"][:3],
                data_type=entity_data["data_type"]
            )
            result.entities.append(entity)
        
        # Basic worksheet recommendation
        from ..llm.response_parser import WorksheetSpec
        worksheet = WorksheetSpec(
            name="Data",
            purpose="Main data sheet",
            data_type="main_data",
            estimated_rows=len(text.split('\n')),
            estimated_columns=max(len(line.split(',')) for line in text.split('\n') if ',' in line) if ',' in text else 3
        )
        result.worksheets.append(worksheet)
        
        result.complexity_score = min(10, max(1, len(result.data_patterns) + len(result.entities)))
        result.processing_notes.append("Analysis performed using pattern-based detection only")
        
        return result
    
    def _enhance_with_relationships(self, analysis: AnalysisResult, text: str) -> AnalysisResult:
        """
        Enhance analysis with relationship mapping.
        
        Args:
            analysis: Initial analysis result
            text: Original text
            
        Returns:
            AnalysisResult: Enhanced analysis with relationships
        """
        try:
            # Map relationships between entities
            relationships = self.relationship_mapper.map_relationships(
                entities=analysis.entities,
                text=text,
                context=analysis.data_patterns
            )
            
            analysis.relationships.extend(relationships)
            
            # Update complexity based on relationships
            if relationships:
                analysis.complexity_score = min(10, analysis.complexity_score + len(relationships))
            
            return analysis
            
        except Exception as e:
            self.logger.warning(f"Relationship mapping failed: {e}")
            return analysis
    
    def _calculate_content_metrics(self, text: str) -> ContentMetrics:
        """Calculate basic metrics about the content."""
        lines = text.split('\n')
        words = text.split()
        sentences = re.split(r'[.!?]+', text)
        paragraphs = [p for p in text.split('\n\n') if p.strip()]
        
        return ContentMetrics(
            total_characters=len(text),
            total_words=len(words),
            total_lines=len(lines),
            paragraph_count=len(paragraphs),
            sentence_count=len([s for s in sentences if s.strip()]),
            numeric_values_count=len(self.patterns['integers'].findall(text)),
            date_patterns_count=sum(len(pattern.findall(text)) for pattern in [
                self.patterns['date_slash'], self.patterns['date_dash'], 
                self.patterns['date_dot'], self.patterns['date_text']
            ]),
            table_like_structures=len(self.patterns['csv_like'].findall(text)) + 
                                len(self.patterns['pipe_table'].findall(text)),
            list_structures=len(self.patterns['bullet_list'].findall(text)) + 
                          len(self.patterns['numbered_list'].findall(text)),
            key_value_pairs=len(self.patterns['colon_kv'].findall(text)) + 
                          len(self.patterns['equals_kv'].findall(text))
        )
    
    def _detect_patterns(self, text: str) -> Dict[str, List[str]]:
        """Detect various patterns in the text."""
        detected_patterns = {}
        
        for pattern_name, pattern in self.patterns.items():
            matches = pattern.findall(text)
            if matches:
                # Limit matches to avoid memory issues
                detected_patterns[pattern_name] = matches[:50]
        
        return detected_patterns
    
    def _classify_content_type(self, patterns: Dict[str, List[str]], text: str) -> str:
        """Classify content type based on detected patterns."""
        # Score different content types
        scores = defaultdict(int)
        
        # Financial content indicators
        if patterns.get('currency') or patterns.get('financial_terms'):
            scores['financial_data'] += 3
        if patterns.get('account_numbers'):
            scores['financial_data'] += 2
        
        # Project content indicators
        if patterns.get('project_terms'):
            scores['project_plan'] += 3
        if patterns.get('priority_indicators'):
            scores['project_plan'] += 2
        
        # Contact/People data indicators
        if patterns.get('email_addresses') or patterns.get('phone_numbers'):
            scores['contact_list'] += 3
        if patterns.get('names'):
            scores['contact_list'] += 2
        
        # Tabular data indicators
        if patterns.get('csv_like') or patterns.get('pipe_table'):
            scores['tabular_data'] += 4
        if patterns.get('tab_separated'):
            scores['tabular_data'] += 3
        
        # List data indicators
        if patterns.get('bullet_list') or patterns.get('numbered_list'):
            scores['list_data'] += 3
        
        # Survey/Form data indicators
        if patterns.get('colon_kv') or patterns.get('equals_kv'):
            scores['survey_data'] += 2
        
        # Time series indicators
        if patterns.get('date_slash') or patterns.get('date_dash'):
            scores['time_series'] += 2
        
        # Inventory/Catalog indicators
        if patterns.get('decimal_numbers') and patterns.get('integers'):
            scores['inventory_data'] += 2
        
        # Return the highest scoring type, or 'mixed_data' if unclear
        if scores:
            return max(scores.items(), key=lambda x: x[1])[0]
        else:
            return 'text_data'
    
    def _calculate_pattern_confidence(self, patterns: Dict[str, List[str]]) -> float:
        """Calculate confidence score based on pattern strength."""
        if not patterns:
            return 0.1
        
        # Weight different pattern types
        weights = {
            'csv_like': 0.3,
            'pipe_table': 0.3,
            'currency': 0.2,
            'date_slash': 0.15,
            'email_addresses': 0.2,
            'bullet_list': 0.1,
            'colon_kv': 0.1
        }
        
        total_score = 0
        max_possible = 0
        
        for pattern_name, matches in patterns.items():
            weight = weights.get(pattern_name, 0.05)
            max_possible += weight
            if matches:
                # Score based on number of matches, capped at weight
                score = min(weight, len(matches) * 0.01)
                total_score += score
        
        return min(1.0, total_score / max_possible if max_possible > 0 else 0.1)
    
    def _recommend_template(self, content_type: str) -> str:
        """Recommend template based on content type."""
        template_mapping = {
            'financial_data': 'financial',
            'project_plan': 'project',
            'contact_list': 'data',
            'tabular_data': 'data',
            'survey_data': 'report',
            'time_series': 'report',
            'inventory_data': 'data'
        }
        
        return template_mapping.get(content_type, 'auto')
    
    def _generate_cache_key(self, text: str, template_hint: str, use_llm: bool) -> str:
        """Generate cache key for analysis results."""
        import hashlib
        content_hash = hashlib.md5(text.encode()).hexdigest()
        return f"{content_hash}_{template_hint}_{use_llm}"
    
    def get_analysis_summary(self, analysis: AnalysisResult) -> Dict[str, Any]:
        """
        Get a summary of the analysis results.
        
        Args:
            analysis: Analysis result to summarize
            
        Returns:
            Dict[str, Any]: Analysis summary
        """
        return {
            "content_type": analysis.content_type,
            "confidence": analysis.confidence,
            "recommended_template": analysis.recommended_template,
            "complexity_score": analysis.complexity_score,
            "data_patterns_count": len(analysis.data_patterns),
            "entities_count": len(analysis.entities),
            "relationships_count": len(analysis.relationships),
            "worksheets_planned": len(analysis.worksheets),
            "key_patterns": [p.pattern_type for p in analysis.data_patterns[:5]],
            "key_entities": [e.name for e in analysis.entities[:5]],
            "processing_notes": analysis.processing_notes
        }
    
    def clear_cache(self) -> None:
        """Clear the analysis cache."""
        cache_size = len(self._analysis_cache)
        self._analysis_cache.clear()
        self.logger.info(f"Cleared {cache_size} cached analysis results")