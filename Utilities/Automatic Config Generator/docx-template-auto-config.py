import os
from typing import Optional
import zipfile
import subprocess
import sys
import shutil
import datetime

def install(package):
    subprocess.check_call([sys.executable, "-m", "pip", "install", package])

try:
    import pandas as pd
    from docxtpl import DocxTemplate
    from bs4 import BeautifulSoup
    import openpyxl
    from docx_charts import Document, Chart
    from docx2pdf import convert
    import jinja2
    if jinja2.__version__ != "3.1.4":
        raise ImportError
except (ModuleNotFoundError, ImportError):
    install("pandas")
    install("docxtpl")
    install("openpyxl")
    install("bs4")
    install("docx_charts")
    install("docx2pdf")
    install("jinja2==3.1.4")
    import pandas as pd
    from docxtpl import DocxTemplate
    from bs4 import BeautifulSoup
    import openpyxl
    from docx_charts import Document, Chart
    from docx2pdf import convert
    import jinja2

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

def output_formatter(value: any, data_type: str, precision: Optional[int]):
    data_type = data_type.lower()
    
    if data_type == "currency":
        if value >= 0:
            return "{:,.{prec}f}".format(value, prec=precision).join(["$", ""])
        else:
            return "({:,.{prec}f})".format(abs(value), prec=precision).join(["$", ""])
    elif data_type == "decimal":
        if value >= 0:
            return "{:,.{prec}f}".format(value, prec=precision)
        else:
            return "({:,.{prec}f})".format(abs(value), prec=precision)
    elif data_type == "percent":
        if value >= 0:
            return "{:,.{prec}f}".format(value, prec=precision).join(["", "%"])
        else:
            return "({:,.{prec}f})".format(abs(value), prec=precision).join(["", "%"])
    elif data_type == "short date":
        if pd.notna(value) and isinstance(value, (datetime.datetime, datetime.date)):
            return value.strftime("%m/%d/%Y")
        else:
            return value
    elif data_type == "medium date":
        if pd.notna(value) and isinstance(value, (datetime.datetime, datetime.date)):
            return value.strftime("%b %d, %Y")  # e.g., Feb 17, 2025
        else:
            return value
    elif data_type == "long date":
        if pd.notna(value) and isinstance(value, (datetime.datetime, datetime.date)):
            return value.strftime("%B %d, %Y")
        else:
            return value
    else:
        return value

def convert_keys_to_str(d):
    if isinstance(d, dict):
        return {str(k): convert_keys_to_str(v) for k, v in d.items()}
    return d  

def format_source_data(source_df, existing_data):
    """Transforms source_df to match the structure of existing_data."""
    
    # Convert DataFrame to dictionary
    if list(existing_data.keys()) == list(source_df.columns[1:]):  
        # Case 1: When the first column is the category (e.g., 'Owner', 'Year')
        formatted_data = (
            source_df.set_index(source_df.columns[0])  # Set first column as index
            .rename_axis(None)  # Remove index name
            .rename(index=str)  # Ensure index values are strings
            .to_dict()
        )
    
    else:  
        # Case 2: When the first column contains categories, but existing data has them as keys
        formatted_data = (
            source_df.set_index(source_df.columns[0])  # Set first column as index
            .rename_axis(None)  # Remove index name
            .T  # Transpose DataFrame
            .rename(index=str)  # Ensure index values are strings
            .to_dict()
        )

    return convert_keys_to_str(formatted_data)

def is_name_true(df, name):
    return df.loc[df["name"] == name, "value"].any()

def get_config_value(df, name):
    return str(df.loc[df["name"] == name, "value"].iloc[0])

tmp_dir = os.path.join("tmp", "workdir")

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

            context = { }
            source_data = row['source_data']
            input_template = row['input_template']
            template_config = row['template_config']
            output_file = row['output_file']

            # 1. Open template file and config file

            template_config_df = load_excel(template_config, "Config")

            variable_start_str = get_config_value(template_config_df, "variable_start_string")
            variable_end_str = get_config_value(template_config_df, "variable_end_string")

            print(variable_end_str)
            print(variable_start_str)

            jinja_env = jinja2.Environment(variable_start_string=variable_start_str, variable_end_string=variable_end_str)
            
            # env = Environment(variable_start_string=variable_start_str, variable_end_string=variable_end_str)
            doc = DocxTemplate(input_template)

            # 2. Update text replacements

            if is_name_true(template_config_df, "update_text"):

                # Loading text configuration
                text_config_df = load_excel(template_config, "Text")
                
                # Loop through each text replacement
                for index, row in text_config_df.iterrows():
                    template_field_name = row['template_field_name']
                    source_tab = row['source_tab']
                    source_row = row['source_row']
                    output_format = row['format']
                    precision = int(row['precision']) if pd.notna(row['precision']) else 2

                    source_df = load_excel(source_data, source_tab)
                    source_df_transposed = source_df.T
                    source_df_transposed.columns = source_df_transposed.iloc[0]
                    source_df_transposed = source_df_transposed[1:]

                    value = source_df_transposed[source_row].iat[0]

                    context[template_field_name] = output_formatter(value, output_format, precision)

                print("Updated text values")

            # 3. Update Tables

            if is_name_true(template_config_df, "update_table"):

                # Loading table configuration
                table_config_df = load_excel(template_config, "Table")

                # Getting distinct table names from the "template_table_name" column
                distinct_table_names = table_config_df['template_table_name'].unique()

                # Loop through each distinct table
                for table in distinct_table_names:
                    # Filter the configuration dataframe for rows related to the current table
                    filtered_df = table_config_df[table_config_df["template_table_name"] == table]

                    table_df = pd.DataFrame()
                    
                    # Loop through each record in the source data
                    for index, row in filtered_df.iterrows():
                        template_field_name = row['template_col_name']  # Field name in the template
                        source_tab = row['source_tab']  # Tab from source data
                        source_col_name = row['source_col_name']  # Column name from source data
                        output_format = row['format']  # Output format (currency, text, date, etc.)
                        precision = int(row['precision']) if pd.notna(row['precision']) else 2  # Default precision is 2

                        # Load the source data for the specific tab
                        source_df = load_excel(source_data, source_tab)

                        table_df[str(template_field_name)] = source_df[source_col_name].apply(lambda x: output_formatter(x, output_format, precision))

                    context[table] = table_df.to_dict(orient="records")

                    print(f"Created table {table}")

            # 4. Update Images

            if is_name_true(template_config_df, "update_images"):
                
                # Loading image configuration
                image_config_df = load_excel(template_config, "Images")

                # Loop through each image replacement
                for index, row in image_config_df.iterrows():
                    template_image_alt_name = row['template_image_alt_name']
                    source_image = row['source_image']

                    doc.replace_pic(template_image_alt_name, source_image)

                print("Updated images")


            # 5. Save changes to document

            doc.render(context, jinja_env)
            doc.save(output_file)

            # Temporarily extract Docx to Zip file
            os.makedirs(tmp_dir, exist_ok=True)
            with zipfile.ZipFile(output_file, "r") as zip_ref:
                zip_ref.extractall(tmp_dir)

            # 6. Update charts

            if is_name_true(template_config_df, "update_chart"):

                document_xml_path = os.path.join(tmp_dir, "word", "document.xml")
                document_rels_xml_path = os.path.join(tmp_dir, "word", "_rels", "document.xml.rels")

                with open(document_xml_path, 'r', encoding='utf-8') as xml_file:
                    xml_contents = xml_file.read()
                with open(document_rels_xml_path, 'r', encoding='utf-8') as xml_file:
                    rels_contents = xml_file.read()

                xml_soup = BeautifulSoup(xml_contents, "xml")
                rels_soup = BeautifulSoup(rels_contents, "xml")

                # Loading chart configuration
                chart_config_df = load_excel(template_config, "Chart")

                # Loop through each chart replacement
                for index, row in chart_config_df.iterrows():
                    template_chart_alt_name = row['template_chart_alt_name']
                    source_tab = row['source_tab']
                    source_df = load_excel(source_data, source_tab)

                    # Find Chart Relationship ID
                    doc_pr = xml_soup.find("wp:docPr", {"descr": template_chart_alt_name})

                    if doc_pr:
                        drawing_container = doc_pr.find_parent("w:drawing")

                        if drawing_container:
                            chart = drawing_container.find("c:chart")
                            if chart and chart.has_attr("r:id"):
                                chart_path = rels_soup.find(attrs={"Id": chart["r:id"]})['Target'] # charts/chart1.xml

                                chart_name = chart_path.split("/")[-1]  # "chart1.xml"

                                chart_xml_path = os.path.join(tmp_dir, "word", "charts", chart_name)
                                chart_rels_xml_path = os.path.join(tmp_dir, "word", "charts", "_rels", chart_name + ".rels")

                                with open(chart_xml_path, 'r', encoding='utf-8') as xml_file:
                                    chart_xml_contents = xml_file.read()
                                with open(chart_rels_xml_path, 'r', encoding='utf-8') as xml_file:
                                    chart_rels_contents = xml_file.read()

                                chart_xml_soup = BeautifulSoup(chart_xml_contents, "xml")
                                chart_rels_soup = BeautifulSoup(chart_rels_contents, "xml")

                                # Get rel_id for embedded Excel
                                chart_ext_rel = chart_xml_soup.find("c:externalData")["r:id"]

                                # 1. Updating embedded Excel documents (backend)

                                embedded_excel_path = chart_rels_soup.find("Relationship", {"Id": chart_ext_rel, "Target": True})['Target']
                                embedded_excel = embedded_excel_path.split("/")[-1]

                                excel_path = os.path.join(tmp_dir, "word", "embeddings", embedded_excel)
                                source_df.to_excel(excel_path, index=False) 

                                print("Updated embedded Excel documents for " + template_chart_alt_name)
                                
                                # 2. Updating XML file (frontend)

                                chart = Chart(chart_xml_path, template_chart_alt_name)

                                # Format source_df to match the Chart structure
                                formatted_data = format_source_data(source_df, chart.data())

                                chart.write(formatted_data)
                                chart.file.close()

                                print("Updated chart XML data for " + template_chart_alt_name)                            
                            else:
                                print("No chart found inside the drawing.")
                        else:
                            print(template_chart_alt_name + " is not a valid chart.")
                    else:
                        print("Could not find " + template_chart_alt_name)
                
            # 7. Update colors

            if is_name_true(template_config_df, "update_colors"):

                color_config_df = load_excel(template_config, "Colors")

                theme_xml_path = os.path.join(tmp_dir, "word", "theme", "theme1.xml")

                with open(theme_xml_path, 'r', encoding='utf-8') as xml_file:
                    contents = xml_file.read()

                soup = BeautifulSoup(contents, "xml")

                for index, row in color_config_df.iterrows():
                    color_name = row['color_name']
                    value = row['value']

                    color_tag = soup.find(f'a:{color_name}').find('a:srgbClr', attrs={'val': True})

                    color_tag['val'] = str(value)

                with open(theme_xml_path, 'w', encoding='utf-8') as file:
                    file.write(str(soup))

                print("Updated colors")

            # Zip up back to docx
            with zipfile.ZipFile(output_file, "w") as new_zip:
                for foldername, subfolders, filenames in os.walk(tmp_dir):
                    for filename in filenames:
                        file_path = os.path.join(foldername, filename)
                        arcname = os.path.relpath(file_path, tmp_dir)
                        new_zip.write(file_path, arcname)

            shutil.rmtree(tmp_dir)

            print(f"Word export outputted to {output_file}")

            if is_name_true(template_config_df, "output_pdf"):
                pdf_output_file = output_file.replace(".docx",".pdf")
                convert(output_file, pdf_output_file)
                print(f"PDF export outputted to {pdf_output_file}")

        print("Successfully finished outputting reports.")
    except Exception as e:
        print(f"Error: {str(e)}")