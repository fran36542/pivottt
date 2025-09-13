import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Alignment, Border, Side, Font
from openpyxl.utils.dataframe import dataframe_to_rows
from io import BytesIO
import re
from datetime import datetime

# Set page configuration
st.set_page_config(page_title="Excel Formatter", page_icon="📊", layout="wide")

# Title and description
st.title("Excel Formatter for Goods Receipt Note")
st.markdown("Upload your Excel file (.xlsx only) and download a formatted version with proper styling.")

# File upload
uploaded_file = st.file_uploader("Choose an Excel file", type=["xlsx"])

def extract_data_from_excel(uploaded_file):
    """Extract data from the Excel file with more robust parsing"""
    try:
        # Read the Excel file with openpyxl to handle merged cells
        wb = openpyxl.load_workbook(uploaded_file, data_only=True)
        ws = wb.active
        
        # Convert worksheet to DataFrame
        data = []
        for row in ws.iter_rows(values_only=True):
            data.append(row)
        
        df = pd.DataFrame(data)
        
        # Find the row that contains the actual data headers
        header_row_idx = None
        for idx, row in df.iterrows():
            row_values = [str(val).strip().lower() if pd.notna(val) else "" for val in row]
            if any('trans date' in val for val in row_values) or any('doc no' in val for val in row_values):
                header_row_idx = idx
                break
        
        # If we found headers, use that row as column names
        if header_row_idx is not None:
            # Get the header row
            header_row = df.iloc[header_row_idx].values
            
            # Create a new DataFrame starting from the next row
            new_data = []
            for i in range(header_row_idx + 1, len(df)):
                row_values = df.iloc[i].values
                # Only add row if it has at least 3 non-empty values
                if sum(pd.notna(val) and str(val).strip() != '' for val in row_values) >= 3:
                    new_data.append(row_values)
            
            df = pd.DataFrame(new_data, columns=header_row)
        else:
            st.warning("Could not find header row. Using default column names.")
            # Use default column names if headers not found
            default_columns = ["Trans Date", "Doc No", "Party Name", "Style No", "Variant Name", 
                              "Net Wt", "Wastage Perc", "Pg Wt", "Pg Wastage Wt", "Line Remark"]
            # Only use as many columns as we have data for
            df.columns = default_columns[:df.shape[1]]
        
        # Remove empty rows and columns
        df = df.dropna(how='all').dropna(axis=1, how='all')
        
        # Standardize column names
        column_mapping = {}
        for col in df.columns:
            col_str = str(col).lower()
            if 'date' in col_str:
                column_mapping[col] = "Trans Date"
            elif 'doc' in col_str or 'dec' in col_str:
                column_mapping[col] = "Doc No"
            elif 'party' in col_str:
                column_mapping[col] = "Party Name"
            elif 'style' in col_str:
                column_mapping[col] = "Style No"
            elif 'variant' in col_str:
                column_mapping[col] = "Variant Name"
            elif 'net' in col_str and 'wt' in col_str:
                column_mapping[col] = "Net Wt"
            elif 'wastage' in col_str and 'perc' in col_str:
                column_mapping[col] = "Wastage Perc"
            elif 'pg wt' in col_str and 'wastage' not in col_str:
                column_mapping[col] = "Pg Wt"
            elif 'pg wastage' in col_str or 'wastage wt' in col_str:
                column_mapping[col] = "Pg Wastage Wt"
            elif 'remark' in col_str or 'line' in col_str:
                column_mapping[col] = "Line Remark"
        
        df = df.rename(columns=column_mapping)
        
        # Ensure we have all required columns, add empty ones if missing
        required_columns = ["Trans Date", "Doc No", "Party Name", "Style No", "Variant Name", 
                           "Net Wt", "Wastage Perc", "Pg Wt", "Pg Wastage Wt", "Line Remark"]
        
        for col in required_columns:
            if col not in df.columns:
                df[col] = ""
        
        # Reorder columns
        df = df[required_columns]
        
        # Remove any remaining empty rows
        df = df.dropna(how='all')
        
        # Clean up data - remove rows that are mostly empty
        df = df[df.apply(lambda row: sum(pd.notna(val) and str(val).strip() != '' for val in row) >= 3, axis=1)]
        
        return df
        
    except Exception as e:
        st.error(f"Error processing Excel file: {e}")
        return None

def extract_date_range(df):
    """Extract date range from the DataFrame"""
    if 'Trans Date' in df.columns and not df.empty:
        try:
            # Convert to datetime and find min/max
            df['Trans Date'] = pd.to_datetime(df['Trans Date'], errors='coerce')
            valid_dates = df['Trans Date'].dropna()
            if not valid_dates.empty:
                min_date = valid_dates.min().strftime('%d/%m/%Y')
                max_date = valid_dates.max().strftime('%d/%m/%Y')
                return min_date, max_date
        except:
            pass
    
    # Return default values if extraction fails
    return "25/08/2025", "03/09/2025"

def format_excel(uploaded_file):
    """Process and format the Excel file"""
    # Extract data from the Excel file
    df = extract_data_from_excel(uploaded_file)
    
    if df is None or df.empty:
        st.error("No data found in the uploaded file. Please check the file format.")
        return None
    
    # Extract date range
    from_date, to_date = extract_date_range(df)
    
    # Create a new workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Formatted Report"
    
    # Define styles
    light_blue_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_aligned = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_aligned = Alignment(horizontal='left', vertical='center', wrap_text=True)
    
    # Add header rows
    ws.merge_cells('A1:J1')
    ws['A1'] = "Trans Type :- GOODS RECEIPT NOTE"
    ws['A1'].alignment = center_aligned
    ws['A1'].font = Font(bold=True, size=12)
    
    ws.merge_cells('A2:J2')
    ws['A2'] = f"From Date :: {from_date} To Date :: {to_date}"
    ws['A2'].alignment = center_aligned
    ws['A2'].font = Font(bold=True, size=12)
    
    # Add column headers with specific height
    headers = ["Trans Date", "Doc No", "Party Name", "Style No", "Variant Name", 
               "Net Wt", "Wastage Perc", "Pg Wt", "Pg Wastage Wt", "Line Remark"]
    
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col_idx, value=header)
        cell.fill = light_blue_fill
        cell.alignment = center_aligned
        cell.font = Font(bold=True)
        cell.border = thin_border
    
    # Set row height for header row
    ws.row_dimensions[3].height = 25
    
    # Set column widths (Line Remark width set to 20 as requested)
    column_widths = [15, 20, 25, 25, 15, 10, 12, 10, 15, 20]  # Line Remark width is 20
    for col_idx, width in enumerate(column_widths, 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width
    
    # Add data rows
    for r_idx, row in df.iterrows():
        for c_idx, col_name in enumerate(headers, 1):
            value = row[col_name] if col_name in row else ""
            cell = ws.cell(row=r_idx+4, column=c_idx, value=value)
            cell.alignment = left_aligned
            cell.border = thin_border
    
    # Set row heights for data rows
    for row in range(4, ws.max_row + 1):
        ws.row_dimensions[row].height = 23
    
    # Add grand total row if there's data
    if ws.max_row > 3:
        total_row = ws.max_row + 1
        ws.merge_cells(f'A{total_row}:E{total_row}')
        ws.cell(row=total_row, column=1, value="Grand Total").alignment = center_aligned
        ws.cell(row=total_row, column=1).font = Font(bold=True)
        
        # Calculate totals for numeric columns
        numeric_cols = [6, 8, 9]  # Net Wt, Pg Wt, Pg Wastage Wt
        for col in numeric_cols:
            col_letter = openpyxl.utils.get_column_letter(col)
            formula = f"=SUM({col_letter}4:{col_letter}{total_row-1})"
            ws.cell(row=total_row, column=col, value=formula)
        
        # For Wastage Perc, calculate average
        wastage_col_letter = openpyxl.utils.get_column_letter(7)
        formula = f"=AVERAGE({wastage_col_letter}4:{wastage_col_letter}{total_row-1})"
        ws.cell(row=total_row, column=7, value=formula)
        
        # Style the total row
        for col in range(1, 11):
            cell = ws.cell(row=total_row, column=col)
            cell.fill = yellow_fill
            cell.border = thin_border
            cell.font = Font(bold=True)
        
        ws.row_dimensions[total_row].height = 25
    
    # Adjust row heights for wrapped text
    for row in range(4, ws.max_row + 1):
        for col in range(1, 11):
            cell = ws.cell(row=row, column=col)
            if cell.value and isinstance(cell.value, str) and len(cell.value) > 30:
                # Calculate needed height based on content length
                lines = len(cell.value) // 30 + 1
                ws.row_dimensions[row].height = 23 * lines
    
    return wb

if uploaded_file is not None:
    # Process the file
    with st.spinner("Processing your file..."):
        # First, let's examine the file structure
        try:
            # Read the file to understand its structure
            wb = openpyxl.load_workbook(uploaded_file, data_only=True)
            ws = wb.active
            
            # Convert to DataFrame for analysis
            data = []
            for row in ws.iter_rows(values_only=True):
                data.append(row)
            
            raw_df = pd.DataFrame(data)
            st.write("File structure analysis:")
            st.write(f"Shape: {raw_df.shape} rows x {raw_df.shape[1]} columns")
            
            # Show first few rows
            st.write("First 10 rows of the uploaded file:")
            st.dataframe(raw_df.head(10))
            
            # Process the file
            formatted_wb = format_excel(uploaded_file)
        except Exception as e:
            st.error(f"Error reading file: {e}")
            formatted_wb = None
    
    if formatted_wb:
        # Save to bytes buffer for download
        buffer = BytesIO()
        formatted_wb.save(buffer)
        buffer.seek(0)
        
        # Download button
        st.success("File processed successfully!")
        st.download_button(
            label="Download Formatted Excel",
            data=buffer,
            file_name="Formatted_Goods_Receipt_Note.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        
        # Show preview
        st.subheader("Preview of Formatted Data")
        try:
            preview_df = pd.read_excel(buffer, engine='openpyxl')
            st.dataframe(preview_df)
        except Exception as e:
            st.warning(f"Could not display preview: {e}. Please download the file to view the formatted version.")
    else:
        st.error("Failed to process the file. Please check the file format.")
else:
    st.info("Please upload an Excel file (.xlsx) to get started.")

# Add instructions
with st.expander("Instructions"):
    st.markdown("""
    1. Upload an Excel file (.xlsx only) containing your Goods Receipt Note data
    2. The app will automatically:
       - Remove all unnecessary rows and columns
       - Extract the date range from your data
       - Format the spreadsheet with proper styling
       - Add headers and footers
       - Apply appropriate column widths and row heights
       - Add borders and color coding
    3. Download the formatted Excel file
    4. The formatted file will include:
       - "Trans Type: GOODS RECEIPT NOTE" header
       - Date range extracted from your data
       - Light blue header row with height 25
       - Yellow grand total row
       - Proper borders and text wrapping
       - Line Remark column width set to 20
    """)