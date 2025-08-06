"""
Setup script for Text to Excel Agent.

This package provides an enterprise-level CLI tool for converting text
to sophisticated Excel files using AI-powered content analysis.
"""

from setuptools import setup, find_packages
from pathlib import Path

# Read the README file
this_directory = Path(__file__).parent
long_description = (this_directory / "README.md").read_text(encoding='utf-8')

# Read requirements
requirements = []
with open('requirements.txt', 'r') as f:
    requirements = [line.strip() for line in f if line.strip() and not line.startswith('#')]

setup(
    name="text-to-excel-agent",
    version="1.0.0",
    author="AI Agent",
    author_email="agent@example.com",
    description="Enterprise text-to-excel conversion agent with intelligent structure detection",
    long_description=long_description,
    long_description_content_type="text/markdown",
    url="https://github.com/your-org/text-to-excel-agent",
    packages=find_packages(where="src"),
    package_dir={"": "src"},
    classifiers=[
        "Development Status :: 4 - Beta",
        "Intended Audience :: Developers",
        "Intended Audience :: End Users/Desktop",
        "License :: OSI Approved :: MIT License",
        "Operating System :: OS Independent",
        "Programming Language :: Python :: 3",
        "Programming Language :: Python :: 3.9",
        "Programming Language :: Python :: 3.10",
        "Programming Language :: Python :: 3.11",
        "Programming Language :: Python :: 3.12",
        "Topic :: Office/Business :: Financial :: Spreadsheet",
        "Topic :: Text Processing :: General",
        "Topic :: Scientific/Engineering :: Artificial Intelligence",
    ],
    python_requires=">=3.9",
    install_requires=requirements,
    extras_require={
        "dev": [
            "pytest>=7.0.0",
            "pytest-asyncio>=0.21.0",
            "pytest-cov>=4.0.0",
            "black>=23.0.0",
            "flake8>=6.0.0",
            "mypy>=1.0.0",
        ],
        "docs": [
            "sphinx>=6.0.0",
            "sphinx-rtd-theme>=1.2.0",
        ],
        "charts": [
            "matplotlib>=3.7.0",
            "seaborn>=0.12.0",
            "plotly>=5.14.0",
        ]
    },
    entry_points={
        "console_scripts": [
            "text-to-excel=text_to_excel_agent.cli:main",
        ],
    },
    include_package_data=True,
    package_data={
        "text_to_excel_agent": [
            "templates/*.yaml",
            "templates/*.json",
        ],
    },
    keywords=[
        "excel", "text-processing", "ai", "claude", "anthropic", 
        "data-analysis", "spreadsheet", "automation", "cli"
    ],
    project_urls={
        "Bug Reports": "https://github.com/your-org/text-to-excel-agent/issues",
        "Source": "https://github.com/your-org/text-to-excel-agent",
        "Documentation": "https://text-to-excel-agent.readthedocs.io/",
    },
)