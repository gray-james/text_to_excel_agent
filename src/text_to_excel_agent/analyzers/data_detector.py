"""
Data detector for the Text to Excel Agent.

This module provides intelligent data type detection and entity extraction
from unstructured text using pattern matching and heuristics.
"""

import re
from typing import Dict, Any, List, Optional, Tuple, Set
from dataclasses import dataclass
from collections import Counter, defaultdict
import logging
from datetime import datetime

from ..utils.logger import get_logger


@dataclass
class DetectedEntity:
    """Represents a detected data entity."""
    name: str
    entity_type: str
    data_type: str
    examples: List[str]
    confidence: float
    frequency: int
    validation_pattern: Optional[str] = None


class DataDetector:
    """
    Intelligent data detector that identifies entities, data types, and patterns
    in unstructured text using advanced pattern matching and heuristics.
    
    Features:
    - Multi-type entity detection (dates, numbers, emails, etc.)
    - Data type inference with confidence scoring
    - Pattern validation and normalization
    - Statistical analysis of detected patterns
    """
    
    def __init__(self):
        """Initialize the data detector with compiled patterns."""
        self.logger = get_logger(__name__)
        self._compile_detection_patterns()
        self._setup_data_type_mappings()
    
    def _compile_detection_patterns(self) -> None:
        """Compile regex patterns for efficient data detection."""
        self.patterns = {
            # Numeric patterns
            'currency': {
                'pattern': re.compile(r'[$£€¥¢₹₽]\s*(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)', re.IGNORECASE),
                'data_type': 'currency',
                'validation': r'^\$?\d{1,3}(?:,\d{3})*(?:\.\d{2})?$'
            },
            'percentage': {
                'pattern': re.compile(r'(\d+(?:\.\d+)?)\s*%'),
                'data_type': 'percentage',
                'validation': r'^\d+(?:\.\d+)?%?$'
            },
            'decimal': {
                'pattern': re.compile(r'\b(\d+\.\d+)\b'),
                'data_type': 'decimal',
                'validation': r'^\d+\.\d+$'
            },
            'integer': {
                'pattern': re.compile(r'\b(\d+)\b'),
                'data_type': 'integer',
                'validation': r'^\d+$'
            },
            'negative_number': {
                'pattern': re.compile(r'\b(-\d+(?:\.\d+)?)\b'),
                'data_type': 'number',
                'validation': r'^-?\d+(?:\.\d+)?$'
            },
            
            # Date and time patterns
            'date_mdy': {
                'pattern': re.compile(r'\b(\d{1,2}/\d{1,2}/\d{2,4})\b'),
                'data_type': 'date',
                'validation': r'^\d{1,2}/\d{1,2}/\d{2,4}$'
            },
            'date_dmy': {
                'pattern': re.compile(r'\b(\d{1,2}-\d{1,2}-\d{2,4})\b'),
                'data_type': 'date',
                'validation': r'^\d{1,2}-\d{1,2}-\d{2,4}$'
            },
            'date_iso': {
                'pattern': re.compile(r'\b(\d{4}-\d{2}-\d{2})\b'),
                'data_type': 'date',
                'validation': r'^\d{4}-\d{2}-\d{2}$'
            },
            'date_text': {
                'pattern': re.compile(r'\b((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{2,4})\b', re.IGNORECASE),
                'data_type': 'date',
                'validation': r'^[A-Za-z]+\s+\d{1,2},?\s+\d{2,4}$'
            },
            'time_12h': {
                'pattern': re.compile(r'\b(\d{1,2}:\d{2}\s*(?:AM|PM))\b', re.IGNORECASE),
                'data_type': 'time',
                'validation': r'^\d{1,2}:\d{2}\s*(?:AM|PM)$'
            },
            'time_24h': {
                'pattern': re.compile(r'\b(\d{1,2}:\d{2}(?::\d{2})?)\b'),
                'data_type': 'time',
                'validation': r'^\d{1,2}:\d{2}(?::\d{2})?$'
            },
            
            # Contact information
            'email': {
                'pattern': re.compile(r'\b([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,})\b'),
                'data_type': 'email',
                'validation': r'^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}$'
            },
            'phone_us': {
                'pattern': re.compile(r'\b(\(?[0-9]{3}\)?[-.\s]?[0-9]{3}[-.\s]?[0-9]{4})\b'),
                'data_type': 'phone',
                'validation': r'^\(?[0-9]{3}\)?[-.\s]?[0-9]{3}[-.\s]?[0-9]{4}$'
            },
            'phone_international': {
                'pattern': re.compile(r'\b(\+\d{1,3}[-.\s]?\d{1,14})\b'),
                'data_type': 'phone',
                'validation': r'^\+\d{1,3}[-.\s]?\d{1,14}$'
            },
            'url': {
                'pattern': re.compile(r'\b(https?://[^\s]+)\b', re.IGNORECASE),
                'data_type': 'url',
                'validation': r'^https?://[^\s]+$'
            },
            
            # Identifiers
            'ssn': {
                'pattern': re.compile(r'\b(\d{3}-\d{2}-\d{4})\b'),
                'data_type': 'ssn',
                'validation': r'^\d{3}-\d{2}-\d{4}$'
            },
            'zip_code': {
                'pattern': re.compile(r'\b(\d{5}(?:-\d{4})?)\b'),
                'data_type': 'zip_code',
                'validation': r'^\d{5}(?:-\d{4})?$'
            },
            'credit_card': {
                'pattern': re.compile(r'\b(\d{4}[-\s]?\d{4}[-\s]?\d{4}[-\s]?\d{4})\b'),
                'data_type': 'credit_card',
                'validation': r'^\d{4}[-\s]?\d{4}[-\s]?\d{4}[-\s]?\d{4}$'
            },
            
            # Names and addresses
            'person_name': {
                'pattern': re.compile(r'\b([A-Z][a-z]+\s+[A-Z][a-z]+(?:\s+[A-Z][a-z]+)?)\b'),
                'data_type': 'person_name',
                'validation': r'^[A-Z][a-z]+(?:\s+[A-Z][a-z]+)+$'
            },
            'company_name': {
                'pattern': re.compile(r'\b([A-Z][A-Za-z\s&]+(?:Inc|LLC|Corp|Ltd|Co)\.?)\b'),
                'data_type': 'company_name',
                'validation': r'^[A-Z][A-Za-z\s&]+(?:Inc|LLC|Corp|Ltd|Co)\.?$'
            },
            'address': {
                'pattern': re.compile(r'\b(\d+\s+[A-Za-z\s]+(?:St|Ave|Rd|Blvd|Dr|Ln|Way)\.?)\b', re.IGNORECASE),
                'data_type': 'address',
                'validation': r'^\d+\s+[A-Za-z\s]+(?:St|Ave|Rd|Blvd|Dr|Ln|Way)\.?$'
            },
            
            # Business/Financial
            'stock_symbol': {
                'pattern': re.compile(r'\b([A-Z]{2,5})\b'),
                'data_type': 'stock_symbol',
                'validation': r'^[A-Z]{2,5}$'
            },
            'account_number': {
                'pattern': re.compile(r'\b(\d{8,12})\b'),
                'data_type': 'account_number',
                'validation': r'^\d{8,12}$'
            },
            'invoice_number': {
                'pattern': re.compile(r'\b(INV-?\d+)\b', re.IGNORECASE),
                'data_type': 'invoice_number',
                'validation': r'^INV-?\d+$'
            },
            
            # Technical
            'ip_address': {
                'pattern': re.compile(r'\b(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})\b'),
                'data_type': 'ip_address',
                'validation': r'^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$'
            },
            'mac_address': {
                'pattern': re.compile(r'\b([0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2})\b'),
                'data_type': 'mac_address',
                'validation': r'^[0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}[:-][0-9A-Fa-f]{2}$'
            },
            
            # Measurements
            'weight': {
                'pattern': re.compile(r'\b(\d+(?:\.\d+)?\s*(?:lbs?|kg|g|oz|pounds?))\b', re.IGNORECASE),
                'data_type': 'weight',
                'validation': r'^\d+(?:\.\d+)?\s*(?:lbs?|kg|g|oz|pounds?)$'
            },
            'distance': {
                'pattern': re.compile(r'\b(\d+(?:\.\d+)?\s*(?:ft|feet|in|inches?|m|meters?|km|miles?))\b', re.IGNORECASE),
                'data_type': 'distance',
                'validation': r'^\d+(?:\.\d+)?\s*(?:ft|feet|in|inches?|m|meters?|km|miles?)$'
            },
            'temperature': {
                'pattern': re.compile(r'\b(\d+(?:\.\d+)?°?\s*[CF])\b', re.IGNORECASE),
                'data_type': 'temperature',
                'validation': r'^\d+(?:\.\d+)?°?\s*[CF]$'
            }
        }
    
    def _setup_data_type_mappings(self) -> None:
        """Set up mappings for data type inference."""
        self.excel_type_mapping = {
            'currency': 'Currency',
            'percentage': 'Percentage',
            'decimal': 'Number',
            'integer': 'Number',
            'number': 'Number',
            'date': 'Date',
            'time': 'Time',
            'email': 'Text',
            'phone': 'Text',
            'url': 'Hyperlink',
            'person_name': 'Text',
            'company_name': 'Text',
            'address': 'Text',
            'zip_code': 'Text',
            'stock_symbol': 'Text',
            'account_number': 'Text',
            'invoice_number': 'Text',
            'ip_address': 'Text',
            'mac_address': 'Text',
            'weight': 'Number',
            'distance': 'Number',
            'temperature': 'Number'
        }
        
        self.confidence_weights = {
            'currency': 0.9,
            'percentage': 0.9,
            'date': 0.8,
            'time': 0.8,
            'email': 0.95,
            'phone': 0.85,
            'url': 0.95,
            'ssn': 0.9,
            'credit_card': 0.85,
            'ip_address': 0.9,
            'mac_address': 0.9,
            'person_name': 0.6,  # Lower confidence due to false positives
            'company_name': 0.7,
            'address': 0.7,
            'stock_symbol': 0.5,  # Very low confidence without context
            'account_number': 0.6,
            'invoice_number': 0.8
        }
    
    def extract_entities(self, text: str, min_confidence: float = 0.5) -> List[Dict[str, Any]]:
        """
        Extract all entities from text with confidence scoring.
        
        Args:
            text: Text to analyze
            min_confidence: Minimum confidence threshold
            
        Returns:
            List[Dict[str, Any]]: List of detected entities
        """
        entities = []
        detected_values = defaultdict(list)
        
        # Detect patterns
        for pattern_name, pattern_info in self.patterns.items():
            matches = pattern_info['pattern'].findall(text)
            if matches:
                # Clean and validate matches
                valid_matches = []
                for match in matches:
                    if isinstance(match, tuple):
                        match = match[0] if match else ""
                    
                    if self._validate_match(match, pattern_info.get('validation')):
                        valid_matches.append(match.strip())
                
                if valid_matches:
                    detected_values[pattern_name] = valid_matches
        
        # Create entity objects
        for pattern_name, matches in detected_values.items():
            if not matches:
                continue
            
            pattern_info = self.patterns[pattern_name]
            data_type = pattern_info['data_type']
            
            # Calculate confidence
            confidence = self._calculate_entity_confidence(
                pattern_name, matches, text
            )
            
            if confidence >= min_confidence:
                # Get unique examples
                unique_matches = list(dict.fromkeys(matches))  # Preserve order
                
                entity = {
                    'name': self._generate_entity_name(pattern_name, data_type),
                    'type': pattern_name,
                    'data_type': self.excel_type_mapping.get(data_type, 'Text'),
                    'examples': unique_matches[:5],  # Limit examples
                    'confidence': confidence,
                    'frequency': len(matches),
                    'validation_pattern': pattern_info.get('validation'),
                    'total_unique_values': len(unique_matches)
                }
                
                entities.append(entity)
        
        # Sort by confidence and frequency
        entities.sort(key=lambda x: (x['confidence'], x['frequency']), reverse=True)
        
        self.logger.info(f"Extracted {len(entities)} entities from text")
        return entities
    
    def detect_data_types(self, values: List[str]) -> Dict[str, Any]:
        """
        Detect data types for a list of values.
        
        Args:
            values: List of string values to analyze
            
        Returns:
            Dict[str, Any]: Data type analysis results
        """
        if not values:
            return {'primary_type': 'text', 'confidence': 0.0, 'patterns': []}
        
        type_scores = defaultdict(int)
        detected_patterns = []
        
        for value in values:
            value = str(value).strip()
            if not value:
                continue
            
            # Test against all patterns
            for pattern_name, pattern_info in self.patterns.items():
                if pattern_info['pattern'].search(value):
                    data_type = pattern_info['data_type']
                    type_scores[data_type] += 1
                    detected_patterns.append(pattern_name)
        
        if not type_scores:
            return {
                'primary_type': 'text',
                'confidence': 1.0,
                'patterns': [],
                'excel_type': 'Text'
            }
        
        # Find primary type
        primary_type = max(type_scores.items(), key=lambda x: x[1])[0]
        confidence = type_scores[primary_type] / len(values)
        
        return {
            'primary_type': primary_type,
            'confidence': confidence,
            'patterns': list(set(detected_patterns)),
            'excel_type': self.excel_type_mapping.get(primary_type, 'Text'),
            'type_distribution': dict(type_scores)
        }
    
    def infer_column_types(self, data_rows: List[List[str]], 
                          headers: Optional[List[str]] = None) -> List[Dict[str, Any]]:
        """
        Infer data types for columns in tabular data.
        
        Args:
            data_rows: List of data rows
            headers: Optional column headers
            
        Returns:
            List[Dict[str, Any]]: Column type information
        """
        if not data_rows:
            return []
        
        # Determine number of columns
        max_cols = max(len(row) for row in data_rows)
        column_info = []
        
        for col_idx in range(max_cols):
            # Extract column values
            column_values = []
            for row in data_rows:
                if col_idx < len(row):
                    column_values.append(row[col_idx])
            
            # Analyze column
            type_info = self.detect_data_types(column_values)
            
            # Generate column name
            if headers and col_idx < len(headers):
                column_name = headers[col_idx]
            else:
                column_name = f"Column_{col_idx + 1}"
            
            # Calculate statistics
            non_empty_values = [v for v in column_values if v.strip()]
            
            column_info.append({
                'name': column_name,
                'index': col_idx,
                'data_type': type_info['primary_type'],
                'excel_type': type_info['excel_type'],
                'confidence': type_info['confidence'],
                'patterns': type_info['patterns'],
                'total_values': len(column_values),
                'non_empty_values': len(non_empty_values),
                'null_percentage': (len(column_values) - len(non_empty_values)) / len(column_values) if column_values else 0,
                'sample_values': non_empty_values[:3],
                'unique_values': len(set(non_empty_values))
            })
        
        return column_info
    
    def _validate_match(self, match: str, validation_pattern: Optional[str]) -> bool:
        """Validate a match against its validation pattern."""
        if not validation_pattern:
            return True
        
        try:
            return bool(re.match(validation_pattern, match, re.IGNORECASE))
        except re.error:
            return True  # If pattern is invalid, accept the match
    
    def _calculate_entity_confidence(self, pattern_name: str, matches: List[str], 
                                   text: str) -> float:
        """Calculate confidence score for detected entity."""
        base_confidence = self.confidence_weights.get(pattern_name, 0.5)
        
        # Adjust based on frequency
        frequency_factor = min(1.0, len(matches) / 10)  # More matches = higher confidence
        
        # Adjust based on uniqueness
        unique_matches = len(set(matches))
        uniqueness_factor = unique_matches / len(matches) if matches else 0
        
        # Adjust based on context (simple heuristic)
        context_factor = 1.0
        if pattern_name in ['person_name', 'company_name']:
            # Lower confidence if too many matches (likely false positives)
            if len(matches) > len(text.split()) * 0.3:
                context_factor = 0.5
        
        # Combine factors
        final_confidence = base_confidence * (
            0.6 +  # Base weight
            0.2 * frequency_factor +
            0.1 * uniqueness_factor +
            0.1 * context_factor
        )
        
        return min(1.0, final_confidence)
    
    def _generate_entity_name(self, pattern_name: str, data_type: str) -> str:
        """Generate a human-readable name for the entity."""
        name_mapping = {
            'currency': 'Currency Amount',
            'percentage': 'Percentage',
            'decimal': 'Decimal Number',
            'integer': 'Integer',
            'date_mdy': 'Date (MM/DD/YYYY)',
            'date_dmy': 'Date (DD-MM-YYYY)',
            'date_iso': 'Date (ISO)',
            'date_text': 'Date (Text)',
            'time_12h': 'Time (12-hour)',
            'time_24h': 'Time (24-hour)',
            'email': 'Email Address',
            'phone_us': 'Phone Number (US)',
            'phone_international': 'Phone Number (International)',
            'url': 'URL',
            'person_name': 'Person Name',
            'company_name': 'Company Name',
            'address': 'Address',
            'zip_code': 'ZIP Code',
            'ssn': 'Social Security Number',
            'credit_card': 'Credit Card Number',
            'stock_symbol': 'Stock Symbol',
            'account_number': 'Account Number',
            'invoice_number': 'Invoice Number',
            'ip_address': 'IP Address',
            'mac_address': 'MAC Address',
            'weight': 'Weight',
            'distance': 'Distance',
            'temperature': 'Temperature'
        }
        
        return name_mapping.get(pattern_name, data_type.title())
    
    def get_detection_stats(self) -> Dict[str, Any]:
        """Get statistics about the detection patterns."""
        return {
            'total_patterns': len(self.patterns),
            'pattern_categories': {
                'numeric': len([p for p in self.patterns if 'number' in p or 'currency' in p or 'percentage' in p]),
                'date_time': len([p for p in self.patterns if 'date' in p or 'time' in p]),
                'contact': len([p for p in self.patterns if any(x in p for x in ['email', 'phone', 'address'])]),
                'identifier': len([p for p in self.patterns if any(x in p for x in ['ssn', 'credit', 'account', 'invoice'])]),
                'technical': len([p for p in self.patterns if any(x in p for x in ['ip', 'mac', 'url'])]),
                'measurement': len([p for p in self.patterns if any(x in p for x in ['weight', 'distance', 'temperature'])])
            },
            'confidence_weights': self.confidence_weights,
            'excel_type_mapping': self.excel_type_mapping
        }