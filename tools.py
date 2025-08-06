import pandas as pd
from langchain_core.tools import tool

@tool
def text_to_excel(text: str, output_path: str = "output.xlsx"):
    """
    Converts a given text into an Excel file.
    The text should be structured in a way that can be easily converted to a table.
    For example, comma-separated values or a markdown table.
    """
    try:
        # This is a placeholder for the actual conversion logic.
        # A more sophisticated implementation would parse the text more intelligently.
        lines = text.strip().split('\n')
        data = [line.split(',') for line in lines]
        df = pd.DataFrame(data[1:], columns=data[0])
        df.to_excel(output_path, index=False)
        return f"Successfully converted text to {output_path}"
    except Exception as e:
        return f"Error converting text to excel: {e}"

@tool
def read_markdown_file(file_path: str):
    """
    Reads the content of a Markdown file.
    """
    try:
        with open(file_path, 'r') as f:
            content = f.read()
        return content
    except Exception as e:
        return f"Error reading markdown file: {e}"
