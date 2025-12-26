import pandas as pd

class ExcelProcessor:
    def __init__(self, excel_file_path):
        self.excel_file_path = excel_file_path
        self.all_data = {}
        self.sheet_headers = {
            'Comparison': None,
            '0008': None,
            '0028': None,
            '0062': None,
            '0025': None,
            'Summary': None,
            'Foodcost': None
        }
        self.sheet_skiprows = {
            # Not using skiprows directly in pd.read_excel anymore, will handle dropping rows in clean_data
        }

    def load_data(self):
        try:
            xls = pd.ExcelFile(self.excel_file_path)
            sheet_names = xls.sheet_names
            print(f"Successfully opened Excel file: {self.excel_file_path}")
            print(f"Sheets found: {sheet_names}\n")

            for sheet_name in sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet_name, header=None) # Load raw data without header
                self.all_data[sheet_name] = df
                print(f"--- Raw Data from sheet: {sheet_name} ---")
                print(df.head())
                print(f"\nColumns in {sheet_name}: {df.columns.tolist()}\n")
            
            return True

        except FileNotFoundError:
            print(f"Error: The file was not found at {self.excel_file_path}")
            return False
        except Exception as e:
            print(f"An error occurred: {e}")
            return False

    def clean_data(self):
        print("\n--- Cleaning Data ---")
        # Comparison Sheet Cleaning
        if 'Comparison' in self.all_data:
            df_comp = self.all_data['Comparison']
            # Identify the header row for 'Comparison'
            # Look for the row containing 'Store', 'Inir Margin', 'Variance after Over / Short'
            header_row_index = -1
            for index, row in df_comp.iterrows():
                if 'Store' in row.values and 'Inir Margin' in row.values:
                    header_row_index = index
                    break
            
            if header_row_index != -1:
                # Set the identified row as headers
                new_columns = df_comp.iloc[header_row_index]
                df_comp = df_comp[header_row_index + 1:].copy() # Data starts after header row
                df_comp.columns = new_columns
                df_comp = df_comp.dropna(how='all') # Drop rows that are entirely empty

                # Rename columns for clarity if they are still 'Unnamed' or have extra spaces
                df_comp = df_comp.rename(columns={
                    'Store': 'Store',
                    'Inir Margin': 'Initial Margin',
                    'Variance after Over / Short': 'Variance After Over/Short'
                })
                # Drop original "Unnamed" columns that are not part of the new header
                df_comp = df_comp.loc[:, ~df_comp.columns.duplicated()]
                df_comp = df_comp.loc[:, df_comp.columns.notna()]
                
                # Convert numeric columns
                numeric_cols = ['Initial Margin', 'Variance After Over/Short']
                for col in numeric_cols:
                    if col in df_comp.columns:
                        df_comp[col] = pd.to_numeric(df_comp[col], errors='coerce')

                self.all_data['Comparison'] = df_comp
                print("Comparison sheet cleaned.")
                print(self.all_data['Comparison'].head()) # Print head of cleaned DataFrame
            else:
                print("Could not find header row for Comparison sheet.")
        
        # Cleaning for Store-Specific Sheets (0008, 0028, 0062, 0025)
        for sheet_name in ['0008', '0028', '0062', '0025']:
            if sheet_name in self.all_data:
                df_store = self.all_data[sheet_name]
                
                # Extract store name from row 1, column 0
                store_full_name = df_store.iloc[1, 0] if pd.notna(df_store.iloc[1, 0]) else f"Store {sheet_name}"
                print(f"Processing sheet {sheet_name}. Store: {store_full_name}")

                # Identify the header row (row 2 contains 'Sub Category / UPC Sell Unit', 'Total Cost', 'GP% After Discount')
                header_row_index = 2
                new_columns = df_store.iloc[header_row_index]
                
                # Clean column names
                cleaned_columns = []
                for i, col_name in enumerate(new_columns):
                    if pd.isna(col_name):
                        # Try to get column name from the row below if it's not NaN
                        # This handles cases where a header is merged
                        if i < len(df_store.columns) and pd.notna(df_store.iloc[header_row_index + 1, i]):
                            cleaned_columns.append(str(df_store.iloc[header_row_index + 1, i]).strip())
                        else:
                            cleaned_columns.append(f"Unnamed_Col_{i}")
                    else:
                        cleaned_col_name = str(col_name).replace('Sub Category / UPC Sell Unit', 'Item').strip()
                        cleaned_col_name = cleaned_col_name.replace('GP% After Discount', 'GP%').strip()
                        cleaned_columns.append(cleaned_col_name)
                
                # Assign new columns to a copy of the dataframe
                df_store_cleaned = df_store[header_row_index + 2:].copy()
                df_store_cleaned.columns = cleaned_columns
                
                # Drop rows that are entirely empty after setting new columns
                df_store_cleaned = df_store_cleaned.dropna(how='all')

                # Remove any remaining 'Unnamed_Col_' columns and also duplicated columns
                df_store_cleaned = df_store_cleaned.loc[:, ~df_store_cleaned.columns.duplicated()]
                df_store_cleaned = df_store_cleaned.loc[:, ~df_store_cleaned.columns.str.contains('Unnamed_Col_')]
                df_store_cleaned = df_store_cleaned.loc[:, df_store_cleaned.columns.notna()] # Drop columns that are entirely NaN after cleaning

                # Drop columns that are mostly empty (e.g., more than 90% NaN)
                threshold = len(df_store_cleaned) * 0.1 # Keep columns with at least 10% non-NaN values
                df_store_cleaned = df_store_cleaned.dropna(axis=1, thresh=threshold)
                
                # Convert numeric columns
                numeric_cols = ['Total Cost', 'GP%']
                for col in numeric_cols:
                    if col in df_store_cleaned.columns:
                        df_store_cleaned[col] = pd.to_numeric(df_store_cleaned[col], errors='coerce')
                
                self.all_data[sheet_name] = df_store_cleaned
                print(f"{sheet_name} sheet cleaned.")
                print(self.all_data[sheet_name].head())
        
        # Cleaning for Foodcost Sheet
        if 'Foodcost' in self.all_data:
            df_foodcost = self.all_data['Foodcost']

            # Extract header from rows 0 and 1
            # Row 0 contains general group names like '# 0008-#0028 (Mesa, Woodridge)'
            # Row 1 contains specific metrics like 'Total Cost', 'Retail', 'Margin'
            
            # Create a new list of column names
            new_foodcost_columns = []
            for col_idx in range(len(df_foodcost.columns)):
                # Get the group header from row 0
                group_header = df_foodcost.iloc[0, col_idx]
                # Get the specific metric from row 1
                metric_header = df_foodcost.iloc[1, col_idx]

                if pd.notna(group_header) and pd.notna(metric_header):
                    new_foodcost_columns.append(f"{group_header} - {metric_header}".strip())
                elif pd.notna(group_header) and pd.isna(metric_header):
                    new_foodcost_columns.append(str(group_header).strip())
                elif pd.isna(group_header) and pd.notna(metric_header):
                    new_foodcost_columns.append(str(metric_header).strip())
                else:
                    new_foodcost_columns.append(f"Unnamed_Col_Foodcost_{col_idx}")

            # Assign new columns and drop the header rows (rows 0 and 1)
            df_foodcost = df_foodcost[2:].copy()
            df_foodcost.columns = new_foodcost_columns
            
            # Clean up the column names further
            df_foodcost = df_foodcost.rename(columns={
                'Unnamed_Col_Foodcost_0': 'MTO Category',
                'Unnamed_Col_Foodcost_1': 'Categories',
                'Unnamed_Col_Foodcost_2': 'Items'
            })

            # Drop rows that are entirely empty
            df_foodcost = df_foodcost.dropna(how='all')
            
            # Drop columns that are mostly empty (e.g., more than 90% NaN)
            threshold = len(df_foodcost) * 0.1
            df_foodcost = df_foodcost.dropna(axis=1, thresh=threshold)

            # Drop duplicate columns, keeping the first occurrence
            df_foodcost = df_foodcost.loc[:, ~df_foodcost.columns.duplicated()]

            # Convert numeric columns
            foodcost_numeric_cols = [col for col in df_foodcost.columns if 'Total Cost' in col or 'Retail' in col or 'Margin' in col]
            for col in foodcost_numeric_cols:
                if col in df_foodcost.columns:
                    df_foodcost[col] = pd.to_numeric(df_foodcost[col], errors='coerce')
            
            self.all_data['Foodcost'] = df_foodcost
            print("Foodcost sheet cleaned.")
            print(self.all_data['Foodcost'].head())
        
        # Cleaning for Summary Sheet
        if 'Summary' in self.all_data:
            df_summary = self.all_data['Summary']

            # Extract metadata from rows 0 and 1
            report_title = df_summary.iloc[0, 0] if pd.notna(df_summary.iloc[0, 0]) else "Summary Report"
            report_date = df_summary.iloc[1, 0] if pd.notna(df_summary.iloc[1, 0]) else "November 2025"
            print(f"Summary Report Title: {report_title}, Date: {report_date}")

            # Combine header rows (rows 2, 3, 4)
            # The structure is complex, so we'll iterate and build the new column names
            new_summary_columns = []
            # Assuming the main categories are in row 2 (index 2 in 0-indexed raw data)
            # and sub-categories in row 3 (index 3) and row 4 (index 4)
            for col_idx in range(len(df_summary.columns)):
                col2 = str(df_summary.iloc[2, col_idx]).strip() if pd.notna(df_summary.iloc[2, col_idx]) else ""
                col3 = str(df_summary.iloc[3, col_idx]).strip() if pd.notna(df_summary.iloc[3, col_idx]) else ""
                col4 = str(df_summary.iloc[4, col_idx]).strip() if pd.notna(df_summary.iloc[4, col_idx]) else ""

                combined_name = ""
                if col2 and col2 != "nan":
                    combined_name += col2
                if col3 and col3 != "nan":
                    if combined_name: combined_name += " - "
                    combined_name += col3
                if col4 and col4 != "nan":
                    if combined_name: combined_name += " - "
                    combined_name += col4
                
                if not combined_name:
                    combined_name = f"Unnamed_Col_Summary_{col_idx}"
                
                new_summary_columns.append(combined_name)
            
            # Data actually starts after row 4 (index 4)
            df_summary = df_summary[5:].copy()
            df_summary.columns = new_summary_columns

            # Drop rows that are entirely empty
            df_summary = df_summary.dropna(how='all')
            
            # Remove any remaining 'Unnamed_Col_' columns and also duplicated columns
            df_summary = df_summary.loc[:, ~df_summary.columns.duplicated()]
            df_summary = df_summary.loc[:, ~df_summary.columns.str.contains('Unnamed_Col_Summary_')]
            df_summary = df_summary.loc[:, df_summary.columns.notna()]

            # Convert numeric columns - this will be highly dependent on the final column names
            # I'll need to inspect the final column names to make this more precise.
            # For now, a general attempt to convert all applicable
            for col in df_summary.columns:
                # Check if column name contains '$' or 'Qty' and convert to numeric
                if '$' in col or 'Qty' in col or 'Cost' in col:
                    df_summary[col] = pd.to_numeric(df_summary[col], errors='coerce')
            
            self.all_data['Summary'] = df_summary
            print("Summary sheet cleaned.")
            print(self.all_data['Summary'].head())




    def get_sheet_info(self):
        for sheet_name, df in self.all_data.items():
            print(f"\n--- Info for sheet: {sheet_name} ---")
            print(df.info())
            print(f"\nSample data for sheet: {sheet_name}\n{df.head()}\n")

if __name__ == "__main__":
    excel_file_path = r"C:\Users\Rauf\11A - Weighted Average Report November 2025.xlsx"
    processor = ExcelProcessor(excel_file_path)
    if processor.load_data():
        processor.get_sheet_info()
