import streamlit as st
import pandas as pd
from excel_processor import ExcelProcessor

# Initialize the ExcelProcessor and load/clean data
@st.cache_resource
def load_and_clean_data(file_path):
    processor = ExcelProcessor(file_path)
    if processor.load_data():
        processor.clean_data()
        return processor.all_data
    return None

excel_file_path = "11A - Weighted Average Report November 2025.xlsx"
cleaned_data = load_and_clean_data(excel_file_path)

st.title("Excel Data Chatbot")

if cleaned_data is None:
    st.error(f"Could not load or clean data from {excel_file_path}. Please ensure the file exists and is accessible.")
else:
    st.success("Excel data loaded and cleaned successfully!")

    # Display available sheets
    st.sidebar.header("Available Sheets")
    for sheet_name in cleaned_data.keys():
        st.sidebar.write(f"- {sheet_name}")

    user_query = st.text_input("Ask me a question about your Excel data:")

    if user_query:
        response = "I'm sorry, I don't understand your question yet. Please try rephrasing or ask a more specific question."

        # Simple keyword-based parsing for demonstration
        user_query_lower = user_query.lower()

        if "comparison" in user_query_lower and "store" in user_query_lower:
            df = cleaned_data.get('Comparison')
            if df is not None:
                store_name_match = None
                # Very basic attempt to find a store name
                for store in df['Store'].unique():
                    if store.lower() in user_query_lower:
                        store_name_match = store
                        break
                
                if store_name_match:
                    store_data = df[df['Store'] == store_name_match]
                    if not store_data.empty:
                        st.write(f"Data for {store_name_match} from Comparison sheet:")
                        st.dataframe(store_data)
                        response = "" # Clear default response
                    else:
                        response = f"Could not find data for store '{store_name_match}' in Comparison sheet."
                else:
                    response = "Please specify a store name (e.g., Mesa, Woodridge, Dilley, Polo) from the Comparison sheet."
            else:
                response = "Comparison sheet not found or not cleaned properly."
        
        # Add more query handling logic for other sheets as needed
        # Example for store-specific sheets:
        for store_sheet_name in ['0008', '0028', '0062', '0025']:
            if store_sheet_name in user_query_lower:
                df = cleaned_data.get(store_sheet_name)
                if df is not None:
                    # Basic query for all data in a store sheet
                    st.write(f"Data from sheet '{store_sheet_name}':")
                    st.dataframe(df)
                    response = ""
                else:
                    response = f"Sheet '{store_sheet_name}' not found or not cleaned properly."
                break # Exit after finding one store sheet match

        # Placeholder for other sheet queries
        if "foodcost" in user_query_lower:
            df = cleaned_data.get('Foodcost')
            if df is not None:
                st.write("Foodcost data:")
                st.dataframe(df)
                response = ""
            else:
                response = "Foodcost sheet not found or not cleaned properly."

        if "summary" in user_query_lower:
            df = cleaned_data.get('Summary')
            if df is not None:
                st.write("Summary data:")
                st.dataframe(df)
                response = ""
            else:
                response = "Summary sheet not found or not cleaned properly."

        if response: # If response is not empty (i.e., no specific data was displayed)
            st.write(response)

st.write("---")
st.write("Chatbot powered by Streamlit and Pandas.")

def summarize_sheet(sheet_df):
    st.write("Summary of numeric columns:")
    numeric_cols = sheet_df.select_dtypes(include=['number'])
    if not numeric_cols.empty:
        st.dataframe(numeric_cols.describe())
    else:
        st.write("No numeric columns to summarize.")

if st.button("Summarize Summary Sheet"):
    summary_df = cleaned_data.get('Summary')
    if summary_df is not None:
        summarize_sheet(summary_df)
    else:
        st.write("Summary sheet not found.")

if "summarize summary" in user_query.lower():
    summary_df = cleaned_data.get('Summary')
    if summary_df is not None:
        summarize_sheet(summary_df)
        response = ""
    else:
        response = "Summary sheet not found."