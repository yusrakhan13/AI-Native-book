from openpyxl import load_workbook

# Load the workbook
excel_file = "UtilityWorkbook.xlsx"
wb = load_workbook(excel_file)

# Select the "SUM_Sheet"
sum_sheet = wb["SUM_Sheet"]

# Read and print cell values
print(f"Cell A1 (SUM_Sheet): {sum_sheet['A1'].value}")
print(f"Cell A2 (SUM_Sheet): {sum_sheet['A2'].value}")
print(f"Cell A3 (SUM_Sheet - formula): {sum_sheet['A3'].value}")

# Select the "VLOOKUP_Sheet"
vlookup_sheet = wb["VLOOKUP_Sheet"]

# Read and print cell values
print(f"Cell A1 (VLOOKUP_Sheet): {vlookup_sheet['A1'].value}")
print(f"Cell B1 (VLOOKUP_Sheet): {vlookup_sheet['B1'].value}")
print(f"Cell C1 (VLOOKUP_Sheet - formula): {vlookup_sheet['C1'].value}")

# Select the "IF_SUM_Sheet"
if_sum_sheet = wb["IF_SUM_Sheet"]

# Read and print cell values
print(f"Cell A1 (IF_SUM_Sheet): {if_sum_sheet['A1'].value}")
print(f"Cell A2 (IF_SUM_Sheet): {if_sum_sheet['A2'].value}")
print(f"Cell A3 (IF_SUM_Sheet - formula): {if_sum_sheet['A3'].value}")

# Close the workbook
wb.close()
