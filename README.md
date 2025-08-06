# Text to Excel Agent

An enterprise-level CLI tool that converts unstructured text into sophisticated Excel files using AI-powered content analysis with Anthropic Claude.

## 🚀 Quick Start for Gemini CLI

### Installation

```bash
# Clone the repository
git clone <repository-url>
cd text_to_excel_agent

# Install the package
pip install -e .

# Set your Anthropic API key
export ANTHROPIC_API_KEY="your-api-key-here"
```

### Basic Usage

```bash
# Convert text directly
text-to-excel "Sales Q1: $100k, Q2: $150k, Q3: $200k" -o sales.xlsx

# Convert from file
text-to-excel -i data.md -o report.xlsx

# Use advanced formatting
text-to-excel -i data.txt -o output.xlsx --format enterprise --charts auto
```

## 📋 Features

### 🧠 AI-Powered Analysis
- **Intelligent Structure Detection**: Automatically identifies optimal Excel layouts
- **Content Classification**: Recognizes financial, project, survey, and other data types
- **Relationship Mapping**: Discovers connections between data elements
- **Multi-language Support**: Powered by Claude-3.5-Sonnet for superior understanding

### 📊 Advanced Excel Generation
- **Multi-worksheet Workbooks**: Automatically creates related worksheets
- **Professional Formatting**: Enterprise-level styling and presentation
- **Dynamic Formulas**: Generates calculations based on data relationships
- **Charts & Visualizations**: Creates appropriate charts automatically
- **Data Validation**: Implements input controls and validation rules

### 🛡️ Enterprise Features
- **Security First**: Input sanitization and validation
- **Error Handling**: Comprehensive error recovery and reporting
- **Performance Optimized**: Caching and resource management
- **Configurable**: Flexible configuration for different environments
- **Logging & Monitoring**: Detailed operation tracking

## 🔧 Installation & Setup

### Prerequisites
- Python 3.9 or higher
- Anthropic API key

### Install from Source
```bash
git clone <repository-url>
cd text_to_excel_agent
pip install -e .
```

### Install from PyPI (when published)
```bash
pip install text-to-excel-agent
```

### Configuration
Set your Anthropic API key:
```bash
export ANTHROPIC_API_KEY="your-api-key-here"
```

Or create a configuration file:
```yaml
# config.yaml
anthropic_api_key: "your-api-key-here"
model:
  name: "claude-3-5-sonnet-20241022"
  max_tokens: 4000
excel:
  format_level: "advanced"
  template_type: "auto"
```

## 📖 Usage Guide

### Command Line Interface

```bash
text-to-excel [OPTIONS] [TEXT]
```

#### Options

**Input Options:**
- `TEXT` - Direct text input (use quotes for multi-word text)
- `-i, --input FILE` - Input file path (.txt, .md, .csv, .json)
- `--batch DIR` - Batch process directory

**Output Options:**
- `-o, --output FILE` - Output Excel file path
- `--output-dir DIR` - Output directory for batch processing

**Processing Options:**
- `--format {basic,advanced,enterprise}` - Excel formatting level
- `--template {auto,financial,project,data,report}` - Template type
- `--charts {none,auto,all}` - Chart generation mode
- `--worksheets N` - Maximum worksheets (0 = auto)

**Model Options:**
- `--model MODEL` - Anthropic model to use
- `--api-key KEY` - API key (overrides environment)
- `--max-tokens N` - Maximum tokens per request

**Configuration:**
- `--config FILE` - Configuration file path
- `--save-config FILE` - Save current config to file

**Logging:**
- `-v, --verbose` - Verbose output
- `--debug` - Debug logging
- `--log-file FILE` - Log to file

**Utility:**
- `--dry-run` - Show what would be done
- `--version` - Show version
- `--help` - Show help message

### Examples

#### Basic Text Conversion
```bash
text-to-excel "Revenue 2023: Q1 $100k, Q2 $150k, Q3 $200k, Q4 $250k" -o revenue.xlsx
```

#### File Conversion with Advanced Features
```bash
text-to-excel -i project_data.md -o project_report.xlsx \
  --format enterprise \
  --template project \
  --charts auto \
  --verbose
```

#### Batch Processing
```bash
text-to-excel --batch ./data_files/ --output-dir ./excel_reports/ \
  --format advanced \
  --template auto
```

#### Custom Configuration
```bash
text-to-excel -i data.txt -o output.xlsx \
  --config my_config.yaml \
  --model claude-3-5-sonnet-20241022 \
  --max-tokens 8000
```

## 🏗️ Architecture

### Core Components

```
text_to_excel_agent/
├── cli.py                 # Command-line interface
├── core/
│   ├── agent.py          # Main orchestrator
│   └── config.py         # Configuration management
├── analyzers/
│   ├── content_analyzer.py    # AI-powered content analysis
│   ├── data_detector.py       # Pattern detection
│   └── relationship_mapper.py # Entity relationships
├── excel/
│   ├── workbook_builder.py   # Excel generation
│   ├── formatter.py          # Styling & formatting
│   ├── formula_engine.py     # Formula generation
│   └── chart_builder.py      # Chart creation
├── llm/
│   ├── claude_client.py      # Anthropic integration
│   ├── prompt_templates.py   # Optimized prompts
│   └── response_parser.py    # Response handling
└── utils/
    ├── exceptions.py         # Error handling
    ├── logger.py            # Logging system
    └── validators.py        # Input validation
```

### Processing Flow

1. **Input Validation** - Sanitize and validate input text/files
2. **Content Analysis** - AI-powered structure detection and classification
3. **Data Extraction** - Extract entities, patterns, and relationships
4. **Excel Planning** - Design optimal workbook structure
5. **Generation** - Create Excel file with formatting, formulas, and charts
6. **Validation** - Verify output quality and completeness

## 🔧 Configuration

### Environment Variables
```bash
export ANTHROPIC_API_KEY="your-api-key"
export TEXT_TO_EXCEL_MODEL="claude-3-5-sonnet-20241022"
export TEXT_TO_EXCEL_FORMAT_LEVEL="advanced"
export TEXT_TO_EXCEL_CACHE_ENABLED="true"
```

### Configuration File Example
```yaml
# config.yaml
anthropic_api_key: "your-api-key-here"

model:
  name: "claude-3-5-sonnet-20241022"
  max_tokens: 4000
  temperature: 0.1
  timeout: 60

excel:
  format_level: "advanced"
  template_type: "auto"
  chart_mode: "auto"
  enable_formulas: true
  enable_charts: true

cache:
  enabled: true
  cache_dir: ".cache"
  ttl_hours: 24

logging:
  level: "INFO"
  file_path: "text_to_excel.log"
  enable_console: true

security:
  validate_inputs: true
  max_input_size_mb: 50
```

## 🧪 Testing

Run the test suite:
```bash
# Install development dependencies
pip install -e ".[dev]"

# Run tests
pytest

# Run with coverage
pytest --cov=text_to_excel_agent --cov-report=html
```

## 📊 Performance

### Benchmarks
- **Small files** (< 1KB): ~2-5 seconds
- **Medium files** (1-10KB): ~5-15 seconds  
- **Large files** (10-100KB): ~15-60 seconds

### Optimization Features
- **Response Caching**: Reduces API calls for similar content
- **Token Optimization**: Efficient prompt engineering
- **Batch Processing**: Process multiple files efficiently
- **Memory Management**: Handles large datasets gracefully

## 🔒 Security

### Input Validation
- File type and size restrictions
- Content sanitization and filtering
- Path traversal protection
- Malicious pattern detection

### API Security
- Secure API key management
- Request rate limiting
- Error message sanitization
- Audit logging

## 🐛 Troubleshooting

### Common Issues

**API Key Not Found**
```bash
export ANTHROPIC_API_KEY="your-api-key-here"
```

**Permission Denied**
```bash
chmod +x text-to-excel
```

**Module Not Found**
```bash
pip install -e .
```

**Large File Processing**
```bash
text-to-excel -i large_file.txt -o output.xlsx --max-tokens 8000
```

### Debug Mode
```bash
text-to-excel -i data.txt -o output.xlsx --debug --log-file debug.log
```

## 📝 License

MIT License - see [LICENSE](LICENSE) file for details.

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests
5. Submit a pull request

## 📞 Support

- **Issues**: [GitHub Issues](https://github.com/your-org/text-to-excel-agent/issues)
- **Documentation**: [Read the Docs](https://text-to-excel-agent.readthedocs.io/)
- **Email**: support@example.com

## 🎯 Roadmap

- [ ] Web interface
- [ ] API server mode
- [ ] Additional chart types
- [ ] Custom templates
- [ ] Multi-language support
- [ ] Cloud deployment options

---

**Ready for Gemini CLI!** 🚀

This agent is designed to be called directly by Gemini CLI with simple commands like:
```bash
text-to-excel "your data here" -o output.xlsx
