"""
Anthropic Claude client for the Text to Excel Agent.

This module provides a robust client for interacting with Anthropic's Claude models,
including error handling, retry logic, caching, and token optimization.
"""

import asyncio
import time
import hashlib
import json
from typing import Dict, Any, Optional, List, Union, Tuple
from dataclasses import dataclass
import logging

try:
    import anthropic
    from anthropic import Anthropic, AsyncAnthropic
    from anthropic.types import Message
except ImportError:
    raise ImportError(
        "anthropic package is required. Install with: pip install anthropic"
    )

from ..core.config import Config, ModelConfig
from ..utils.exceptions import LLMError, ConfigurationError
from ..utils.logger import PerformanceLogger, get_logger
from .response_parser import ResponseParser


@dataclass
class TokenUsage:
    """Token usage statistics for API calls."""
    input_tokens: int
    output_tokens: int
    total_tokens: int
    cost_estimate: float = 0.0


@dataclass
class LLMResponse:
    """Response from LLM API call."""
    content: str
    token_usage: TokenUsage
    model: str
    response_time: float
    cached: bool = False
    metadata: Dict[str, Any] = None


class ClaudeClient:
    """
    Enterprise-grade client for Anthropic Claude API with advanced features.
    
    Features:
    - Automatic retry with exponential backoff
    - Response caching for cost optimization
    - Token usage tracking and optimization
    - Error handling and logging
    - Rate limiting compliance
    - Model selection optimization
    """
    
    # Model pricing (per 1K tokens) - update as needed
    MODEL_PRICING = {
        "claude-3-5-sonnet-20241022": {"input": 0.003, "output": 0.015},
        "claude-3-haiku-20240307": {"input": 0.00025, "output": 0.00125},
        "claude-3-opus-20240229": {"input": 0.015, "output": 0.075}
    }
    
    def __init__(self, config: Config):
        """
        Initialize Claude client with configuration.
        
        Args:
            config: Application configuration
            
        Raises:
            ConfigurationError: If configuration is invalid
        """
        self.config = config
        self.logger = get_logger(__name__)
        self.response_parser = ResponseParser()
        
        # Validate API key
        if not config.anthropic_api_key:
            raise ConfigurationError(
                "Anthropic API key is required. Set ANTHROPIC_API_KEY environment variable."
            )
        
        # Initialize clients
        try:
            self.client = Anthropic(api_key=config.anthropic_api_key)
            self.async_client = AsyncAnthropic(api_key=config.anthropic_api_key)
        except Exception as e:
            raise ConfigurationError(f"Failed to initialize Anthropic client: {e}")
        
        # Initialize cache
        self._cache = {}
        self._cache_stats = {"hits": 0, "misses": 0}
        
        # Token usage tracking
        self._total_tokens_used = 0
        self._total_cost = 0.0
        
        self.logger.info(f"Claude client initialized with model: {config.model.name}")
    
    def generate_response(self, prompt: str, system_prompt: Optional[str] = None,
                         temperature: Optional[float] = None,
                         max_tokens: Optional[int] = None,
                         use_cache: bool = True) -> LLMResponse:
        """
        Generate a response from Claude with comprehensive error handling.
        
        Args:
            prompt: User prompt/message
            system_prompt: Optional system prompt for context
            temperature: Model temperature (overrides config)
            max_tokens: Maximum tokens (overrides config)
            use_cache: Whether to use response caching
            
        Returns:
            LLMResponse: Complete response with metadata
            
        Raises:
            LLMError: If API call fails after retries
        """
        # Use config defaults if not specified
        temperature = temperature or self.config.model.temperature
        max_tokens = max_tokens or self.config.model.max_tokens
        
        # Check cache first
        if use_cache and self.config.cache.enabled:
            cache_key = self._generate_cache_key(prompt, system_prompt, temperature, max_tokens)
            cached_response = self._get_cached_response(cache_key)
            if cached_response:
                self._cache_stats["hits"] += 1
                self.logger.debug(f"Cache hit for prompt hash: {cache_key[:8]}...")
                return cached_response
            self._cache_stats["misses"] += 1
        
        # Prepare messages
        messages = [{"role": "user", "content": prompt}]
        
        # Make API call with retries
        start_time = time.time()
        response = self._make_api_call_with_retry(
            messages=messages,
            system=system_prompt,
            temperature=temperature,
            max_tokens=max_tokens
        )
        response_time = time.time() - start_time
        
        # Parse response
        content = response.content[0].text if response.content else ""
        
        # Calculate token usage and cost
        token_usage = TokenUsage(
            input_tokens=response.usage.input_tokens,
            output_tokens=response.usage.output_tokens,
            total_tokens=response.usage.input_tokens + response.usage.output_tokens,
            cost_estimate=self._calculate_cost(response.usage, self.config.model.name)
        )
        
        # Update tracking
        self._total_tokens_used += token_usage.total_tokens
        self._total_cost += token_usage.cost_estimate
        
        # Create response object
        llm_response = LLMResponse(
            content=content,
            token_usage=token_usage,
            model=self.config.model.name,
            response_time=response_time,
            cached=False,
            metadata={
                "system_prompt": system_prompt,
                "temperature": temperature,
                "max_tokens": max_tokens
            }
        )
        
        # Cache response if enabled
        if use_cache and self.config.cache.enabled:
            self._cache_response(cache_key, llm_response)
        
        self.logger.info(
            f"Generated response: {token_usage.total_tokens} tokens, "
            f"${token_usage.cost_estimate:.4f}, {response_time:.2f}s"
        )
        
        return llm_response
    
    async def generate_response_async(self, prompt: str, system_prompt: Optional[str] = None,
                                    temperature: Optional[float] = None,
                                    max_tokens: Optional[int] = None,
                                    use_cache: bool = True) -> LLMResponse:
        """
        Async version of generate_response for concurrent processing.
        
        Args:
            prompt: User prompt/message
            system_prompt: Optional system prompt for context
            temperature: Model temperature (overrides config)
            max_tokens: Maximum tokens (overrides config)
            use_cache: Whether to use response caching
            
        Returns:
            LLMResponse: Complete response with metadata
        """
        # Use config defaults if not specified
        temperature = temperature or self.config.model.temperature
        max_tokens = max_tokens or self.config.model.max_tokens
        
        # Check cache first
        if use_cache and self.config.cache.enabled:
            cache_key = self._generate_cache_key(prompt, system_prompt, temperature, max_tokens)
            cached_response = self._get_cached_response(cache_key)
            if cached_response:
                self._cache_stats["hits"] += 1
                return cached_response
            self._cache_stats["misses"] += 1
        
        # Prepare messages
        messages = [{"role": "user", "content": prompt}]
        
        # Make async API call with retries
        start_time = time.time()
        response = await self._make_async_api_call_with_retry(
            messages=messages,
            system=system_prompt,
            temperature=temperature,
            max_tokens=max_tokens
        )
        response_time = time.time() - start_time
        
        # Parse response
        content = response.content[0].text if response.content else ""
        
        # Calculate token usage and cost
        token_usage = TokenUsage(
            input_tokens=response.usage.input_tokens,
            output_tokens=response.usage.output_tokens,
            total_tokens=response.usage.input_tokens + response.usage.output_tokens,
            cost_estimate=self._calculate_cost(response.usage, self.config.model.name)
        )
        
        # Update tracking
        self._total_tokens_used += token_usage.total_tokens
        self._total_cost += token_usage.cost_estimate
        
        # Create response object
        llm_response = LLMResponse(
            content=content,
            token_usage=token_usage,
            model=self.config.model.name,
            response_time=response_time,
            cached=False,
            metadata={
                "system_prompt": system_prompt,
                "temperature": temperature,
                "max_tokens": max_tokens
            }
        )
        
        # Cache response if enabled
        if use_cache and self.config.cache.enabled:
            self._cache_response(cache_key, llm_response)
        
        return llm_response
    
    def _make_api_call_with_retry(self, messages: List[Dict[str, str]], 
                                 system: Optional[str] = None,
                                 temperature: float = 0.1,
                                 max_tokens: int = 4000) -> Message:
        """
        Make API call with exponential backoff retry logic.
        
        Args:
            messages: List of message dictionaries
            system: System prompt
            temperature: Model temperature
            max_tokens: Maximum tokens
            
        Returns:
            Message: API response
            
        Raises:
            LLMError: If all retries fail
        """
        last_exception = None
        
        for attempt in range(self.config.model.max_retries):
            try:
                with PerformanceLogger(f"Claude API call (attempt {attempt + 1})"):
                    response = self.client.messages.create(
                        model=self.config.model.name,
                        max_tokens=max_tokens,
                        temperature=temperature,
                        system=system,
                        messages=messages
                    )
                    return response
                    
            except anthropic.RateLimitError as e:
                last_exception = e
                retry_after = getattr(e, 'retry_after', None) or (2 ** attempt)
                self.logger.warning(f"Rate limit hit, retrying in {retry_after}s")
                time.sleep(retry_after)
                
            except anthropic.APIError as e:
                last_exception = e
                if e.status_code >= 500:  # Server errors are retryable
                    delay = self.config.model.retry_delay * (2 ** attempt)
                    self.logger.warning(f"Server error {e.status_code}, retrying in {delay}s")
                    time.sleep(delay)
                else:
                    # Client errors are not retryable
                    break
                    
            except Exception as e:
                last_exception = e
                delay = self.config.model.retry_delay * (2 ** attempt)
                self.logger.warning(f"Unexpected error, retrying in {delay}s: {e}")
                time.sleep(delay)
        
        # All retries failed
        error_msg = f"API call failed after {self.config.model.max_retries} attempts"
        if last_exception:
            error_msg += f": {last_exception}"
        
        raise LLMError(
            error_msg,
            api_error=str(last_exception) if last_exception else None,
            status_code=getattr(last_exception, 'status_code', None)
        )
    
    async def _make_async_api_call_with_retry(self, messages: List[Dict[str, str]], 
                                            system: Optional[str] = None,
                                            temperature: float = 0.1,
                                            max_tokens: int = 4000) -> Message:
        """Async version of _make_api_call_with_retry."""
        last_exception = None
        
        for attempt in range(self.config.model.max_retries):
            try:
                response = await self.async_client.messages.create(
                    model=self.config.model.name,
                    max_tokens=max_tokens,
                    temperature=temperature,
                    system=system,
                    messages=messages
                )
                return response
                
            except anthropic.RateLimitError as e:
                last_exception = e
                retry_after = getattr(e, 'retry_after', None) or (2 ** attempt)
                self.logger.warning(f"Rate limit hit, retrying in {retry_after}s")
                await asyncio.sleep(retry_after)
                
            except anthropic.APIError as e:
                last_exception = e
                if e.status_code >= 500:
                    delay = self.config.model.retry_delay * (2 ** attempt)
                    self.logger.warning(f"Server error {e.status_code}, retrying in {delay}s")
                    await asyncio.sleep(delay)
                else:
                    break
                    
            except Exception as e:
                last_exception = e
                delay = self.config.model.retry_delay * (2 ** attempt)
                self.logger.warning(f"Unexpected error, retrying in {delay}s: {e}")
                await asyncio.sleep(delay)
        
        # All retries failed
        error_msg = f"Async API call failed after {self.config.model.max_retries} attempts"
        if last_exception:
            error_msg += f": {last_exception}"
        
        raise LLMError(
            error_msg,
            api_error=str(last_exception) if last_exception else None,
            status_code=getattr(last_exception, 'status_code', None)
        )
    
    def _generate_cache_key(self, prompt: str, system_prompt: Optional[str],
                           temperature: float, max_tokens: int) -> str:
        """Generate cache key for request parameters."""
        cache_data = {
            "prompt": prompt,
            "system_prompt": system_prompt,
            "temperature": temperature,
            "max_tokens": max_tokens,
            "model": self.config.model.name
        }
        cache_string = json.dumps(cache_data, sort_keys=True)
        return hashlib.sha256(cache_string.encode()).hexdigest()
    
    def _get_cached_response(self, cache_key: str) -> Optional[LLMResponse]:
        """Get cached response if available and not expired."""
        if cache_key not in self._cache:
            return None
        
        cached_data = self._cache[cache_key]
        
        # Check if cache entry is expired
        if time.time() - cached_data["timestamp"] > self.config.cache.ttl_hours * 3600:
            del self._cache[cache_key]
            return None
        
        # Return cached response with updated metadata
        response = cached_data["response"]
        response.cached = True
        return response
    
    def _cache_response(self, cache_key: str, response: LLMResponse) -> None:
        """Cache response with timestamp."""
        self._cache[cache_key] = {
            "response": response,
            "timestamp": time.time()
        }
        
        # Clean up old cache entries if needed
        self._cleanup_cache()
    
    def _cleanup_cache(self) -> None:
        """Clean up expired cache entries."""
        current_time = time.time()
        ttl_seconds = self.config.cache.ttl_hours * 3600
        
        expired_keys = [
            key for key, data in self._cache.items()
            if current_time - data["timestamp"] > ttl_seconds
        ]
        
        for key in expired_keys:
            del self._cache[key]
        
        if expired_keys:
            self.logger.debug(f"Cleaned up {len(expired_keys)} expired cache entries")
    
    def _calculate_cost(self, usage: Any, model: str) -> float:
        """Calculate estimated cost for token usage."""
        if model not in self.MODEL_PRICING:
            return 0.0
        
        pricing = self.MODEL_PRICING[model]
        input_cost = (usage.input_tokens / 1000) * pricing["input"]
        output_cost = (usage.output_tokens / 1000) * pricing["output"]
        
        return input_cost + output_cost
    
    def get_usage_stats(self) -> Dict[str, Any]:
        """Get comprehensive usage statistics."""
        return {
            "total_tokens_used": self._total_tokens_used,
            "total_cost_estimate": self._total_cost,
            "cache_stats": self._cache_stats.copy(),
            "cache_size": len(self._cache),
            "model": self.config.model.name
        }
    
    def clear_cache(self) -> None:
        """Clear all cached responses."""
        cache_size = len(self._cache)
        self._cache.clear()
        self._cache_stats = {"hits": 0, "misses": 0}
        self.logger.info(f"Cleared {cache_size} cached responses")
    
    def optimize_model_selection(self, task_complexity: str = "medium") -> str:
        """
        Recommend optimal model based on task complexity and cost considerations.
        
        Args:
            task_complexity: Task complexity level (simple, medium, complex)
            
        Returns:
            str: Recommended model name
        """
        if task_complexity == "simple":
            return "claude-3-haiku-20240307"  # Fastest and cheapest
        elif task_complexity == "complex":
            return "claude-3-opus-20240229"   # Most capable
        else:
            return "claude-3-5-sonnet-20241022"  # Best balance
    
    def estimate_cost(self, prompt: str, system_prompt: Optional[str] = None,
                     estimated_response_tokens: int = 1000) -> float:
        """
        Estimate cost for a request before making it.
        
        Args:
            prompt: User prompt
            system_prompt: System prompt
            estimated_response_tokens: Estimated response length
            
        Returns:
            float: Estimated cost in USD
        """
        # Rough token estimation (4 characters per token average)
        input_tokens = len(prompt) // 4
        if system_prompt:
            input_tokens += len(system_prompt) // 4
        
        if self.config.model.name in self.MODEL_PRICING:
            pricing = self.MODEL_PRICING[self.config.model.name]
            input_cost = (input_tokens / 1000) * pricing["input"]
            output_cost = (estimated_response_tokens / 1000) * pricing["output"]
            return input_cost + output_cost
        
        return 0.0
    
    def __del__(self):
        """Cleanup when client is destroyed."""
        if hasattr(self, 'logger'):
            stats = self.get_usage_stats()
            self.logger.info(f"Claude client destroyed. Final stats: {stats}")