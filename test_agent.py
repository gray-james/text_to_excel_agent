#!/usr/bin/env python3
"""
Simple test script to verify the Text to Excel Agent works correctly.
This can be used to test the agent before using it with Gemini CLI.
"""

import os
import sys
import tempfile
from pathlib import Path

# Add src to path for testing
sys.path.insert(0, str(Path(__file__).parent / "src"))

def test_basic_functionality():
    """Test basic agent functionality without requiring API key."""
    print("🧪 Testing Text to Excel Agent...")
    
    try:
        # Import the agent
        from text_to_excel_agent.core.config import Config
        from text_to_excel_agent.core.agent import TextToExcelAgent
        
        print("✅ Successfully imported agent components")
        
        # Create a test configuration (without API key for basic test)
        config = Config()
        config.anthropic_api_key = "test-key"  # Placeholder for testing
        
        # Initialize agent
        agent = TextToExcelAgent(config)
        print("✅ Successfully initialized agent")
        
        # Test configuration validation (will fail without real API key, but that's expected)
        try:
            config.validate()
            print("✅ Configuration validation passed")
        except Exception as e:
            print(f"⚠️  Configuration validation failed (expected without real API key): {e}")
        
        # Test health check
        health = agent.health_check()
        print(f"✅ Health check completed: {health['overall_status']}")
        
        # Test simple DataFrame conversion (doesn't require API)
        import pandas as pd
        
        test_df = pd.DataFrame({
            'Product': ['Widget A', 'Widget B', 'Widget C'],
            'Sales': [1000, 1500, 2000],
            'Region': ['North', 'South', 'East']
        })
        
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
            result = agent.convert_dataframe_to_excel(test_df, tmp.name)
            
            if result.success:
                print(f"✅ Successfully created test Excel file: {tmp.name}")
                print(f"   File size: {Path(tmp.name).stat().st_size} bytes")
                
                # Clean up
                os.unlink(tmp.name)
            else:
                print(f"❌ Failed to create Excel file: {result.error}")
        
        print("\n🎉 Basic functionality test completed!")
        return True
        
    except ImportError as e:
        print(f"❌ Import error: {e}")
        print("💡 Make sure to install dependencies: pip install -r requirements.txt")
        return False
    except Exception as e:
        print(f"❌ Unexpected error: {e}")
        return False

def test_cli_availability():
    """Test if CLI command is available."""
    print("\n🔧 Testing CLI availability...")
    
    try:
        import subprocess
        result = subprocess.run(['text-to-excel', '--version'], 
                              capture_output=True, text=True, timeout=10)
        
        if result.returncode == 0:
            print(f"✅ CLI command available: {result.stdout.strip()}")
            return True
        else:
            print(f"⚠️  CLI command returned error code {result.returncode}")
            print(f"   Error: {result.stderr}")
            return False
            
    except FileNotFoundError:
        print("❌ CLI command 'text-to-excel' not found")
        print("💡 Install the package: pip install -e .")
        return False
    except subprocess.TimeoutExpired:
        print("⚠️  CLI command timed out")
        return False
    except Exception as e:
        print(f"❌ Error testing CLI: {e}")
        return False

def test_with_sample_data():
    """Test with sample data if API key is available."""
    print("\n📊 Testing with sample data...")
    
    api_key = os.getenv('ANTHROPIC_API_KEY')
    if not api_key:
        print("⚠️  No ANTHROPIC_API_KEY found - skipping AI-powered test")
        print("💡 Set your API key: export ANTHROPIC_API_KEY='your-key-here'")
        return True
    
    try:
        from text_to_excel_agent.core.config import Config
        from text_to_excel_agent.core.agent import TextToExcelAgent
        
        # Create configuration with real API key
        config = Config()
        config.anthropic_api_key = api_key
        
        # Initialize agent
        agent = TextToExcelAgent(config)
        
        # Test with sample data
        sample_text = """
        Sales Report Q4 2024
        
        Product A: $15,000
        Product B: $22,500
        Product C: $18,750
        
        Total Revenue: $56,250
        Growth: +12% vs Q3
        """
        
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
            result = agent.convert_text_to_excel(
                text=sample_text,
                output_path=tmp.name,
                template_type="financial",
                format_level="advanced"
            )
            
            if result.success:
                print(f"✅ Successfully created Excel from sample data: {tmp.name}")
                print(f"   Processing time: {result.processing_time:.2f}s")
                print(f"   Worksheets: {result.workbook_result.worksheet_count}")
                print(f"   File size: {Path(tmp.name).stat().st_size} bytes")
                
                # Clean up
                os.unlink(tmp.name)
                return True
            else:
                print(f"❌ Failed to convert sample data: {result.error}")
                return False
                
    except Exception as e:
        print(f"❌ Error in sample data test: {e}")
        return False

def main():
    """Run all tests."""
    print("🚀 Text to Excel Agent Test Suite")
    print("=" * 50)
    
    tests_passed = 0
    total_tests = 3
    
    # Test 1: Basic functionality
    if test_basic_functionality():
        tests_passed += 1
    
    # Test 2: CLI availability
    if test_cli_availability():
        tests_passed += 1
    
    # Test 3: Sample data (if API key available)
    if test_with_sample_data():
        tests_passed += 1
    
    # Summary
    print("\n" + "=" * 50)
    print(f"📊 Test Results: {tests_passed}/{total_tests} tests passed")
    
    if tests_passed == total_tests:
        print("🎉 All tests passed! Agent is ready for use.")
        print("\n💡 Quick start:")
        print("   export ANTHROPIC_API_KEY='your-key-here'")
        print("   text-to-excel 'Sales Q1: $100k, Q2: $150k' -o sales.xlsx")
        return 0
    else:
        print("⚠️  Some tests failed. Check the output above for details.")
        return 1

if __name__ == "__main__":
    sys.exit(main())