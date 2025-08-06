#!/bin/bash
# Installation script for Text to Excel Agent
# This script sets up the agent for use with Gemini CLI

set -e  # Exit on any error

echo "🚀 Installing Text to Excel Agent for Gemini CLI"
echo "================================================"

# Check Python version
echo "📋 Checking Python version..."
python_version=$(python3 --version 2>&1 | cut -d' ' -f2)
required_version="3.9"

if python3 -c "import sys; exit(0 if sys.version_info >= (3, 9) else 1)"; then
    echo "✅ Python $python_version is compatible"
else
    echo "❌ Python 3.9+ required. Found: $python_version"
    echo "Please upgrade Python and try again."
    exit 1
fi

# Check if pip is available
echo "📋 Checking pip..."
if command -v pip3 &> /dev/null; then
    echo "✅ pip3 is available"
else
    echo "❌ pip3 not found. Please install pip and try again."
    exit 1
fi

# Install the package
echo "📦 Installing Text to Excel Agent..."
pip3 install -e .

# Verify installation
echo "🔍 Verifying installation..."
if command -v text-to-excel &> /dev/null; then
    echo "✅ text-to-excel command is available"
    text-to-excel --version
else
    echo "⚠️  text-to-excel command not found in PATH"
    echo "You may need to add ~/.local/bin to your PATH"
fi

# Check for API key
echo "🔑 Checking for Anthropic API key..."
if [ -n "$ANTHROPIC_API_KEY" ]; then
    echo "✅ ANTHROPIC_API_KEY is set"
else
    echo "⚠️  ANTHROPIC_API_KEY not found"
    echo ""
    echo "To use the agent, set your API key:"
    echo "  export ANTHROPIC_API_KEY='your-api-key-here'"
    echo ""
    echo "Add this to your ~/.bashrc or ~/.zshrc to make it permanent:"
    echo "  echo 'export ANTHROPIC_API_KEY=\"your-api-key-here\"' >> ~/.bashrc"
fi

# Run basic test
echo "🧪 Running basic functionality test..."
if python3 test_agent.py > /dev/null 2>&1; then
    echo "✅ Basic functionality test passed"
else
    echo "⚠️  Basic functionality test had issues (this may be normal without API key)"
fi

echo ""
echo "🎉 Installation completed!"
echo ""
echo "Quick start:"
echo "  1. Set your API key: export ANTHROPIC_API_KEY='your-key-here'"
echo "  2. Test the agent: text-to-excel 'Sales Q1: \$100k, Q2: \$150k' -o test.xlsx"
echo "  3. View help: text-to-excel --help"
echo ""
echo "For Gemini CLI, you can now use commands like:"
echo "  text-to-excel \"your data here\" -o output.xlsx"
echo ""
echo "📚 See README.md for detailed usage instructions."