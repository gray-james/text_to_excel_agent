"""
Relationship mapper for the Text to Excel Agent.

This module identifies and maps relationships between detected entities
to help create more sophisticated Excel structures with linked data.
"""

import re
from typing import Dict, Any, List, Optional, Tuple, Set
from dataclasses import dataclass
from collections import defaultdict, Counter
import logging

from ..llm.response_parser import Entity, DataPattern, Relationship
from ..utils.logger import get_logger


@dataclass
class RelationshipCandidate:
    """Represents a potential relationship between entities."""
    source_entity: str
    target_entity: str
    relationship_type: str
    evidence: List[str]
    confidence: float
    context: str


class RelationshipMapper:
    """
    Intelligent relationship mapper that identifies connections between
    detected entities to create more sophisticated Excel structures.
    
    Features:
    - Pattern-based relationship detection
    - Contextual relationship inference
    - Hierarchical structure identification
    - Temporal relationship mapping
    - Confidence scoring for relationships
    """
    
    def __init__(self):
        """Initialize the relationship mapper."""
        self.logger = get_logger(__name__)
        self._setup_relationship_patterns()
        self._setup_relationship_types()
    
    def _setup_relationship_patterns(self) -> None:
        """Set up patterns for detecting relationships."""
        self.relationship_patterns = {
            # Hierarchical relationships
            'parent_child': [
                re.compile(r'(\w+)\s+(?:contains?|includes?|has)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:of|in|under|within)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s*->\s*(\w+)'),
                re.compile(r'(\w+)\s*:\s*(\w+)')
            ],
            
            # Temporal relationships
            'temporal': [
                re.compile(r'(\w+)\s+(?:before|after|during|while)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:then|next|followed by)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:starts?|begins?|ends?)\s+(\w+)', re.IGNORECASE)
            ],
            
            # Causal relationships
            'causal': [
                re.compile(r'(\w+)\s+(?:causes?|leads? to|results? in)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:because of|due to)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:affects?|impacts?)\s+(\w+)', re.IGNORECASE)
            ],
            
            # Associative relationships
            'associative': [
                re.compile(r'(\w+)\s+(?:and|with|plus)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s*[,&]\s*(\w+)'),
                re.compile(r'(\w+)\s+(?:relates? to|associated with)\s+(\w+)', re.IGNORECASE)
            ],
            
            # Quantitative relationships
            'quantitative': [
                re.compile(r'(\w+)\s+(?:is|equals?|totals?)\s+(\d+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:per|for each)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:rate|ratio|percentage)\s+(?:of|to)\s+(\w+)', re.IGNORECASE)
            ],
            
            # Ownership relationships
            'ownership': [
                re.compile(r'(\w+)\'s\s+(\w+)'),
                re.compile(r'(\w+)\s+(?:owns?|belongs? to|possessed by)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:assigned to|allocated to)\s+(\w+)', re.IGNORECASE)
            ],
            
            # Comparison relationships
            'comparison': [
                re.compile(r'(\w+)\s+(?:vs?\.?|versus|compared to)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:greater than|less than|equal to)\s+(\w+)', re.IGNORECASE),
                re.compile(r'(\w+)\s+(?:higher|lower|same as)\s+(\w+)', re.IGNORECASE)
            ]
        }
    
    def _setup_relationship_types(self) -> None:
        """Set up relationship type definitions and Excel implications."""
        self.relationship_types = {
            'one_to_many': {
                'description': 'One entity relates to multiple instances of another',
                'excel_implication': 'Separate worksheets with lookup relationships',
                'examples': ['Customer -> Orders', 'Department -> Employees']
            },
            'many_to_many': {
                'description': 'Multiple entities relate to multiple other entities',
                'excel_implication': 'Junction table or pivot table structure',
                'examples': ['Students -> Courses', 'Products -> Categories']
            },
            'hierarchical': {
                'description': 'Parent-child or tree-like structure',
                'excel_implication': 'Indented structure or separate hierarchy sheet',
                'examples': ['Organization Chart', 'Product Categories']
            },
            'temporal': {
                'description': 'Time-based sequence or dependency',
                'excel_implication': 'Timeline or Gantt chart structure',
                'examples': ['Project Tasks', 'Process Steps']
            },
            'aggregation': {
                'description': 'Summary or rollup relationship',
                'excel_implication': 'Summary rows or pivot table',
                'examples': ['Monthly Totals', 'Category Summaries']
            },
            'lookup': {
                'description': 'Reference or lookup relationship',
                'excel_implication': 'VLOOKUP or reference table',
                'examples': ['Product Codes', 'Employee IDs']
            }
        }
        
        self.confidence_weights = {
            'pattern_match': 0.4,
            'entity_proximity': 0.2,
            'frequency': 0.2,
            'context_relevance': 0.2
        }
    
    def map_relationships(self, entities: List[Entity], text: str, 
                         context: List[DataPattern]) -> List[Relationship]:
        """
        Map relationships between entities based on text analysis.
        
        Args:
            entities: List of detected entities
            text: Original text content
            context: Data patterns for additional context
            
        Returns:
            List[Relationship]: Detected relationships
        """
        if len(entities) < 2:
            return []
        
        relationships = []
        
        # Find relationship candidates
        candidates = self._find_relationship_candidates(entities, text)
        
        # Analyze entity co-occurrence
        cooccurrence_relationships = self._analyze_entity_cooccurrence(entities, text)
        candidates.extend(cooccurrence_relationships)
        
        # Infer structural relationships
        structural_relationships = self._infer_structural_relationships(entities, context)
        candidates.extend(structural_relationships)
        
        # Score and filter candidates
        scored_candidates = self._score_relationship_candidates(candidates, text)
        
        # Convert high-confidence candidates to relationships
        for candidate in scored_candidates:
            if candidate.confidence >= 0.5:  # Minimum confidence threshold
                relationship = Relationship(
                    source=candidate.source_entity,
                    target=candidate.target_entity,
                    relationship_type=candidate.relationship_type,
                    description=self._generate_relationship_description(candidate),
                    confidence=candidate.confidence
                )
                relationships.append(relationship)
        
        # Remove duplicate relationships
        relationships = self._deduplicate_relationships(relationships)
        
        self.logger.info(f"Mapped {len(relationships)} relationships from {len(entities)} entities")
        return relationships
    
    def _find_relationship_candidates(self, entities: List[Entity], 
                                    text: str) -> List[RelationshipCandidate]:
        """Find relationship candidates using pattern matching."""
        candidates = []
        entity_names = {entity.name.lower(): entity.name for entity in entities}
        
        for rel_type, patterns in self.relationship_patterns.items():
            for pattern in patterns:
                matches = pattern.finditer(text)
                
                for match in matches:
                    groups = match.groups()
                    if len(groups) >= 2:
                        source_term = groups[0].lower().strip()
                        target_term = groups[1].lower().strip()
                        
                        # Check if terms match entity names
                        source_entity = None
                        target_entity = None
                        
                        for entity_key, entity_name in entity_names.items():
                            if source_term in entity_key or entity_key in source_term:
                                source_entity = entity_name
                            if target_term in entity_key or entity_key in target_term:
                                target_entity = entity_name
                        
                        if source_entity and target_entity and source_entity != target_entity:
                            candidate = RelationshipCandidate(
                                source_entity=source_entity,
                                target_entity=target_entity,
                                relationship_type=rel_type,
                                evidence=[match.group(0)],
                                confidence=0.0,  # Will be calculated later
                                context=self._extract_context(text, match.start(), match.end())
                            )
                            candidates.append(candidate)
        
        return candidates
    
    def _analyze_entity_cooccurrence(self, entities: List[Entity], 
                                   text: str) -> List[RelationshipCandidate]:
        """Analyze entity co-occurrence patterns."""
        candidates = []
        lines = text.split('\n')
        
        # Find entities that appear in the same lines
        entity_positions = defaultdict(list)
        
        for line_idx, line in enumerate(lines):
            line_lower = line.lower()
            for entity in entities:
                # Check if any entity examples appear in this line
                for example in entity.examples:
                    if example.lower() in line_lower:
                        entity_positions[entity.name].append(line_idx)
                        break
        
        # Find co-occurring entities
        entity_names = list(entity_positions.keys())
        for i, entity1 in enumerate(entity_names):
            for entity2 in entity_names[i+1:]:
                # Find common lines
                common_lines = set(entity_positions[entity1]) & set(entity_positions[entity2])
                
                if common_lines:
                    # Determine relationship type based on entity types
                    rel_type = self._infer_relationship_type_from_entities(
                        next(e for e in entities if e.name == entity1),
                        next(e for e in entities if e.name == entity2)
                    )
                    
                    candidate = RelationshipCandidate(
                        source_entity=entity1,
                        target_entity=entity2,
                        relationship_type=rel_type,
                        evidence=[f"Co-occur in {len(common_lines)} lines"],
                        confidence=0.0,
                        context=f"Found together in lines: {sorted(list(common_lines))[:5]}"
                    )
                    candidates.append(candidate)
        
        return candidates
    
    def _infer_structural_relationships(self, entities: List[Entity], 
                                      context: List[DataPattern]) -> List[RelationshipCandidate]:
        """Infer relationships based on data structure patterns."""
        candidates = []
        
        # Group entities by data type
        entities_by_type = defaultdict(list)
        for entity in entities:
            entities_by_type[entity.data_type].append(entity)
        
        # Look for hierarchical patterns
        for pattern in context:
            if pattern.pattern_type in ['hierarchical', 'indented_blocks']:
                # Infer parent-child relationships
                text_entities = [e for e in entities if e.data_type == 'Text']
                if len(text_entities) >= 2:
                    for i, parent in enumerate(text_entities[:-1]):
                        child = text_entities[i + 1]
                        candidate = RelationshipCandidate(
                            source_entity=parent.name,
                            target_entity=child.name,
                            relationship_type='hierarchical',
                            evidence=[f"Hierarchical pattern: {pattern.description}"],
                            confidence=0.0,
                            context="Inferred from hierarchical structure"
                        )
                        candidates.append(candidate)
        
        # Look for quantitative relationships
        numeric_entities = entities_by_type.get('Number', []) + entities_by_type.get('Currency', [])
        text_entities = entities_by_type.get('Text', [])
        
        if numeric_entities and text_entities:
            for text_entity in text_entities:
                for numeric_entity in numeric_entities:
                    candidate = RelationshipCandidate(
                        source_entity=text_entity.name,
                        target_entity=numeric_entity.name,
                        relationship_type='quantitative',
                        evidence=["Text entity with numeric values"],
                        confidence=0.0,
                        context="Inferred from data type patterns"
                    )
                    candidates.append(candidate)
        
        # Look for temporal relationships
        date_entities = entities_by_type.get('Date', []) + entities_by_type.get('Time', [])
        if len(date_entities) >= 2:
            for i, start_entity in enumerate(date_entities[:-1]):
                end_entity = date_entities[i + 1]
                candidate = RelationshipCandidate(
                    source_entity=start_entity.name,
                    target_entity=end_entity.name,
                    relationship_type='temporal',
                    evidence=["Sequential date/time entities"],
                    confidence=0.0,
                    context="Inferred from temporal sequence"
                )
                candidates.append(candidate)
        
        return candidates
    
    def _score_relationship_candidates(self, candidates: List[RelationshipCandidate], 
                                     text: str) -> List[RelationshipCandidate]:
        """Score relationship candidates based on various factors."""
        for candidate in candidates:
            scores = {}
            
            # Pattern match score
            scores['pattern_match'] = 0.8 if candidate.evidence else 0.3
            
            # Entity proximity score (how close entities appear in text)
            scores['entity_proximity'] = self._calculate_proximity_score(
                candidate.source_entity, candidate.target_entity, text
            )
            
            # Frequency score (how often the relationship appears)
            scores['frequency'] = min(1.0, len(candidate.evidence) / 5.0)
            
            # Context relevance score
            scores['context_relevance'] = self._calculate_context_relevance(candidate)
            
            # Calculate weighted confidence
            candidate.confidence = sum(
                scores[factor] * weight 
                for factor, weight in self.confidence_weights.items()
            )
        
        # Sort by confidence
        candidates.sort(key=lambda x: x.confidence, reverse=True)
        return candidates
    
    def _calculate_proximity_score(self, entity1: str, entity2: str, text: str) -> float:
        """Calculate how close two entities appear in the text."""
        entity1_positions = []
        entity2_positions = []
        
        # Find all positions of entity mentions
        words = text.lower().split()
        entity1_lower = entity1.lower()
        entity2_lower = entity2.lower()
        
        for i, word in enumerate(words):
            if entity1_lower in word:
                entity1_positions.append(i)
            if entity2_lower in word:
                entity2_positions.append(i)
        
        if not entity1_positions or not entity2_positions:
            return 0.0
        
        # Find minimum distance
        min_distance = float('inf')
        for pos1 in entity1_positions:
            for pos2 in entity2_positions:
                distance = abs(pos1 - pos2)
                min_distance = min(min_distance, distance)
        
        # Convert distance to score (closer = higher score)
        if min_distance == float('inf'):
            return 0.0
        
        return max(0.0, 1.0 - (min_distance / 50.0))  # Normalize to 0-1
    
    def _calculate_context_relevance(self, candidate: RelationshipCandidate) -> float:
        """Calculate context relevance score."""
        # Simple heuristic based on relationship type and context
        type_relevance = {
            'hierarchical': 0.8,
            'temporal': 0.7,
            'quantitative': 0.9,
            'causal': 0.6,
            'associative': 0.5,
            'ownership': 0.7,
            'comparison': 0.6
        }
        
        base_score = type_relevance.get(candidate.relationship_type, 0.5)
        
        # Boost score if context contains relevant keywords
        context_keywords = {
            'hierarchical': ['parent', 'child', 'under', 'contains', 'includes'],
            'temporal': ['before', 'after', 'during', 'sequence', 'timeline'],
            'quantitative': ['total', 'sum', 'amount', 'value', 'measure'],
            'causal': ['because', 'causes', 'results', 'leads to'],
            'ownership': ['owns', 'belongs', 'assigned', 'allocated']
        }
        
        keywords = context_keywords.get(candidate.relationship_type, [])
        context_lower = candidate.context.lower()
        
        keyword_matches = sum(1 for keyword in keywords if keyword in context_lower)
        keyword_boost = min(0.3, keyword_matches * 0.1)
        
        return min(1.0, base_score + keyword_boost)
    
    def _infer_relationship_type_from_entities(self, entity1: Entity, entity2: Entity) -> str:
        """Infer relationship type based on entity characteristics."""
        # Simple heuristics based on entity types
        if entity1.data_type == 'Date' or entity2.data_type == 'Date':
            return 'temporal'
        elif entity1.data_type in ['Number', 'Currency'] or entity2.data_type in ['Number', 'Currency']:
            return 'quantitative'
        elif 'name' in entity1.name.lower() or 'name' in entity2.name.lower():
            return 'lookup'
        else:
            return 'associative'
    
    def _extract_context(self, text: str, start: int, end: int, 
                        context_window: int = 50) -> str:
        """Extract context around a match."""
        context_start = max(0, start - context_window)
        context_end = min(len(text), end + context_window)
        return text[context_start:context_end].strip()
    
    def _generate_relationship_description(self, candidate: RelationshipCandidate) -> str:
        """Generate a human-readable description of the relationship."""
        descriptions = {
            'hierarchical': f"{candidate.source_entity} contains or includes {candidate.target_entity}",
            'temporal': f"{candidate.source_entity} occurs in sequence with {candidate.target_entity}",
            'quantitative': f"{candidate.source_entity} has a measurable relationship with {candidate.target_entity}",
            'causal': f"{candidate.source_entity} causes or influences {candidate.target_entity}",
            'associative': f"{candidate.source_entity} is associated with {candidate.target_entity}",
            'ownership': f"{candidate.source_entity} owns or is assigned to {candidate.target_entity}",
            'comparison': f"{candidate.source_entity} is compared to {candidate.target_entity}",
            'lookup': f"{candidate.source_entity} references {candidate.target_entity}"
        }
        
        return descriptions.get(
            candidate.relationship_type, 
            f"{candidate.source_entity} relates to {candidate.target_entity}"
        )
    
    def _deduplicate_relationships(self, relationships: List[Relationship]) -> List[Relationship]:
        """Remove duplicate relationships."""
        seen = set()
        unique_relationships = []
        
        for rel in relationships:
            # Create a key that's order-independent for bidirectional relationships
            key1 = (rel.source, rel.target, rel.relationship_type)
            key2 = (rel.target, rel.source, rel.relationship_type)
            
            if key1 not in seen and key2 not in seen:
                seen.add(key1)
                unique_relationships.append(rel)
        
        return unique_relationships
    
    def analyze_relationship_implications(self, relationships: List[Relationship]) -> Dict[str, Any]:
        """
        Analyze relationships to determine Excel structure implications.
        
        Args:
            relationships: List of detected relationships
            
        Returns:
            Dict[str, Any]: Analysis of Excel structure implications
        """
        implications = {
            'suggested_worksheets': [],
            'lookup_tables_needed': [],
            'formula_opportunities': [],
            'chart_recommendations': [],
            'data_validation_rules': []
        }
        
        # Analyze relationship types
        relationship_counts = Counter(rel.relationship_type for rel in relationships)
        
        # Hierarchical relationships suggest separate worksheets
        if relationship_counts.get('hierarchical', 0) > 0:
            implications['suggested_worksheets'].append({
                'name': 'Hierarchy',
                'purpose': 'Hierarchical data structure',
                'type': 'hierarchy'
            })
        
        # Lookup relationships suggest reference tables
        lookup_rels = [rel for rel in relationships if rel.relationship_type == 'lookup']
        for rel in lookup_rels:
            implications['lookup_tables_needed'].append({
                'table_name': f"{rel.target}_Lookup",
                'key_field': rel.target,
                'description': f"Lookup table for {rel.target} values"
            })
        
        # Quantitative relationships suggest formulas
        quant_rels = [rel for rel in relationships if rel.relationship_type == 'quantitative']
        for rel in quant_rels:
            implications['formula_opportunities'].append({
                'formula_type': 'SUM/AVERAGE',
                'description': f"Calculate totals or averages for {rel.target} by {rel.source}",
                'source_field': rel.source,
                'target_field': rel.target
            })
        
        # Temporal relationships suggest timeline charts
        if relationship_counts.get('temporal', 0) > 0:
            implications['chart_recommendations'].append({
                'chart_type': 'Timeline/Gantt',
                'description': 'Timeline chart for temporal relationships',
                'data_source': 'temporal_data'
            })
        
        return implications
    
    def get_relationship_stats(self, relationships: List[Relationship]) -> Dict[str, Any]:
        """Get statistics about detected relationships."""
        if not relationships:
            return {'total_relationships': 0}
        
        relationship_types = [rel.relationship_type for rel in relationships]
        confidence_scores = [rel.confidence for rel in relationships]
        
        return {
            'total_relationships': len(relationships),
            'relationship_type_distribution': dict(Counter(relationship_types)),
            'average_confidence': sum(confidence_scores) / len(confidence_scores),
            'high_confidence_count': len([c for c in confidence_scores if c >= 0.8]),
            'unique_entities_involved': len(set(
                [rel.source for rel in relationships] + 
                [rel.target for rel in relationships]
            )),
            'most_common_relationship_type': Counter(relationship_types).most_common(1)[0] if relationship_types else None
        }