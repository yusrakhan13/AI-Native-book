import pandas as pd
from openpyxl import load_workbook

def process_excel_with_pandas(file_path):
    """
    Loads an Excel workbook, processes each sheet using pandas,
    and prints information about the processed data.
    """
    try:
        workbook = load_workbook(file_path)
        
        print(f"Processing Excel file: {file_path}")
        
        for sheet_name in workbook.sheetnames:
            print(f"\n--- Sheet: {sheet_name} ---")
            df = pd.read_excel(file_path, sheet_name=sheet_name)
            
            print("DataFrame Head:")
            print(df.head())
            
            print("\nDataFrame Info:")
            df.info()
            
            print("\nDataFrame Description:")
            print(df.describe())
            
    except FileNotFoundError:
        print(f"Error: The file '{file_path}' was not found.")
    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == "__main__":
    excel_file = "UtilityWorkbook.xlsx"
    process_excel_with_pandas(excel_file)

