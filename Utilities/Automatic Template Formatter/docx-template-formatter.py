import os
from typing import Optional
import subprocess
import sys
import re

def install(package):
    subprocess.check_call([sys.executable, "-m", "pip", "install", package])

try:
    import pandas as pd
    from docx import Document
except (ModuleNotFoundError, ImportError):
    install("pandas")
    install("python-docx")
    import pandas as pd
    from docx import Document

def load_excel(file_path: Optional[str] = None, sheet_name: str = 0) -> pd.DataFrame:
    """
    Load Excel file.
    
    Parameters:
        file_path: Path to Excel file. If None, uses 'config.xlsx' in current directory
        sheet_name: Sheet index to read (default: 0)
    
    Returns:
        pd.DataFrame: Configuration data
    """
    if file_path is None:
        file_path = os.path.join(os.getcwd(), "config.xlsx")
        
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Excel file not found at: {file_path}")
        
    try:
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        return df
    except Exception as e:
        raise Exception(f"Failed to read Excel file: {str(e)}")

def replace_string_in_docx(doc: Document, old_start: str, old_end: str, new_start: str, new_end: str):
    pattern = re.compile(rf"{re.escape(old_start)}(.*?){re.escape(old_end)}")

    def replace_text_in_runs(runs):
        for run in runs:
            if old_start in run.text and old_end in run.text:
                run.text = pattern.sub(lambda m: f"{new_start}{m.group(1).strip().replace(' ', '_')}{new_end}", run.text)

    # Replace in paragraphs while preserving formatting
    for paragraph in doc.paragraphs:
        replace_text_in_runs(paragraph.runs)

    # Replace in tables while preserving formatting
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_text_in_runs(paragraph.runs)

    return doc



if __name__ == "__main__":
    try:
        # Loading config file
        config_df = load_excel()

        # Reading each row in config file
        for index, row in config_df.iterrows():
            # Skip row if marked false
            if not row['active']:
                print(f"Skipping template {index+1}...")
                continue

            print(f"Updating template {index+1}...")

            input_template = row['input_template']
            output_template = row['output_template']
            template_start_delimiter = row['template_start_delimiter']
            template_end_delimiter = row['template_end_delimiter']

            # 1. Open template file

            doc = Document(input_template)

            # 2. Update delimiters

            doc = replace_string_in_docx(
                doc, 
                old_start=template_start_delimiter, 
                old_end=template_end_delimiter, 
                new_start="{{", 
                new_end="}}"
            )

            doc.save(output_template)

            
        print("Successfully finished outputting reports.")
    except Exception as e:
        print(f"Error: {str(e)}")