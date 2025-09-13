import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Alignment, Border, Side, Font
from openpyxl.utils.dataframe import dataframe_to_rows
from io import BytesIO
import re
from datetime import datetime

# Set page configuration
st.set_page_config(page_title="Factory Outward Report Formatter", page_icon="📊", layout="wide")

# Title and description
st.title("Factory Outward (SALE INVOICE) Report Formatter")
st.markdown("Upload your Excel file (.xlsx only) and download a formatted Factory Outward Report.")

# File upload
uploaded_file = st.file_uploader("Choose an Excel file", type=["xlsx"])

def extract_data_from_excel(uploaded_file):
    """Extract data from the Excel file for Factory Outward Report"""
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
            
            # Look for any column that might indicate this is the header row
            header_indicators = ['party', 'karat', 'net', 'pg', 'wastage', 'weight', 'perc', 'percentage']
            indicator_count = sum(1 for val in row_values if any(indicator in val for indicator in header_indicators))
            
            if indicator_count >= 2:  # At least 2 header indicators
                header_row_idx = idx
                break
        
        # If we didn't find headers, look for any row with data
        if header_row_idx is None:
            for idx, row in df.iterrows():
                non_empty_count = sum(pd.notna(val) and str(val).strip() != '' for val in row)
                if non_empty_count >= 3:  # At least 3 non-empty cells
                    header_row_idx = idx
                    break
        
        # If we still didn't find headers, use the first row
        if header_row_idx is None:
            header_row_idx = 0
        
        # Get the header row
        header_row = df.iloc[header_row_idx].values
        
        # Create a new DataFrame starting from the next row
        new_data = []
        for i in range(header_row_idx + 1, len(df)):
            row_values = df.iloc[i].values
            # Only add row if it has at least 2 non-empty values
            non_empty_count = sum(pd.notna(val) and str(val).strip() != '' for val in row_values)
            if non_empty_count >= 2:
                new_data.append(row_values)
        
        df = pd.DataFrame(new_data, columns=header_row)
        
        # Remove empty rows and columns
        df = df.dropna(how='all').dropna(axis=1, how='all')
        
        # Standardize column names
        column_mapping = {}
        for col in df.columns:
            col_str = str(col).lower()
            
            # Map to standard column names
            if 'party' in col_str and 'name' in col_str:
                column_mapping[col] = "Party Name"
            elif 'karat' in col_str or 'carat' in col_str:
                column_mapping[col] = "KARAT"
            elif ('net' in col_str or 'gross' in col_str) and ('wt' in col_str or 'weight' in col_str):
                column_mapping[col] = "Sum of Net Wt"
            elif 'pg' in col_str and ('wt' in col_str or 'weight' in col_str) and 'wastage' not in col_str:
                column_mapping[col] = "Sum of Pg Wt"
            elif 'wastage' in col_str and ('perc' in col_str or 'percentage' in col_str):
                column_mapping[col] = "Sum of Wastage Perc"
            elif ('pg' in col_str or 'pure' in col_str) and 'wastage' in col_str and ('wt' in col_str or 'weight' in col_str):
                column_mapping[col] = "Sum of Pg Wastage Wt"
            elif 'wastage' in col_str and ('wt' in col_str or 'weight' in col_str):
                column_mapping[col] = "Sum of Pg Wastage Wt"
        
        df = df.rename(columns=column_mapping)
        
        # Ensure we have all required columns, add empty ones if missing
        required_columns = ["Party Name", "KARAT", "Sum of Net Wt", "Sum of Pg Wt", 
                           "Sum of Wastage Perc", "Sum of Pg Wastage Wt"]
        
        for col in required_columns:
            if col not in df.columns:
                df[col] = ""
        
        # Reorder columns
        df = df[required_columns]
        
        # Remove any remaining empty rows
        df = df.dropna(how='all')
        
        # Clean up data - remove rows that are mostly empty
        df = df[df.apply(lambda row: sum(pd.notna(val) and str(val).strip() != '' for val in row) >= 2, axis=1)]
        
        # Convert numeric columns to appropriate types
        numeric_columns = ["Sum of Net Wt", "Sum of Pg Wt", "Sum of Wastage Perc", "Sum of Pg Wastage Wt"]
        for col in numeric_columns:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')
        
        return df
        
    except Exception as e:
        st.error(f"Error processing Excel file: {e}")
        return None

def extract_date_range(uploaded_file):
    """Extract date range from the uploaded file"""
    try:
        # Try to find date information in the file
        wb = openpyxl.load_workbook(uploaded_file, data_only=True)
        ws = wb.active
        
        for row in ws.iter_rows(values_only=True):
            for cell in row:
                if cell and isinstance(cell, str) and 'date' in cell.lower():
                    # Try to extract date range from the cell
                    date_pattern = r'\d{2}[-/]\d{2}[-/]\d{4}'
                    dates = re.findall(date_pattern, cell)
                    if len(dates) >= 2:
                        return dates[0], dates[1]
        
        # If no date found, use default
        return "01-09-2025", "02-09-2025"
    except:
        return "01-09-2025", "02-09-2025"

def format_factory_outward_excel(uploaded_file):
    """Process and format the Excel file for Factory Outward Report"""
    # Extract data from the Excel file
    if uploaded_file:
        df = extract_data_from_excel(uploaded_file)
        from_date, to_date = extract_date_range(uploaded_file)
        
        # If no data was extracted, show error and return
        if df is None or df.empty:
            st.error("No data could be extracted from the uploaded file. Please check the file format.")
            return None, None
    else:
        st.info("Please upload a file to get started.")
        return None, None
    
    # Create a new workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Factory Outward Report"
    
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
    ws.merge_cells('A1:F1')
    ws['A1'] = "Factory Outward ( SALE INVOICE ) Report Summary"
    ws['A1'].alignment = center_aligned
    ws['A1'].font = Font(bold=True, size=14)
    
    ws.merge_cells('A2:F2')
    ws['A2'] = f"Date From {from_date} to {to_date}"
    ws['A2'].alignment = center_aligned
    ws['A2'].font = Font(bold=True, size=12)
    
    # Add column headers with specific height
    headers = ["Party Name", "KARAT", "Sum of Net Wt", "Sum of Pg Wt", 
               "Sum of Wastage Perc", "Sum of Pg Wastage Wt"]
    
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col_idx, value=header)
        cell.fill = light_blue_fill
        cell.alignment = center_aligned
        cell.font = Font(bold=True)
        cell.border = thin_border
    
    # Set row height for header row
    ws.row_dimensions[3].height = 25
    
    # Set column widths
    column_widths = [30, 10, 15, 15, 18, 20]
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
        ws.row_dimensions[row].height = 20
    
    # Add grand total row if there's data
    if ws.max_row > 3:
        total_row = ws.max_row + 1
        ws.merge_cells(f'A{total_row}:B{total_row}')
        ws.cell(row=total_row, column=1, value="Grand Total").alignment = center_aligned
        ws.cell(row=total_row, column=1).font = Font(bold=True)
        
        # Calculate totals for numeric columns
        numeric_cols = [3, 4, 5, 6]  # Sum of Net Wt, Sum of Pg Wt, Sum of Wastage Perc, Sum of Pg Wastage Wt
        for col in numeric_cols:
            col_letter = openpyxl.utils.get_column_letter(col)
            formula = f"=SUM({col_letter}4:{col_letter}{total_row-1})"
            ws.cell(row=total_row, column=col, value=formula)
        
        # Style the total row
        for col in range(1, 7):
            cell = ws.cell(row=total_row, column=col)
            cell.fill = yellow_fill
            cell.border = thin_border
            cell.font = Font(bold=True)
        
        ws.row_dimensions[total_row].height = 25
    
    return wb, df

if uploaded_file is not None:
    # Process the file
    with st.spinner("Processing your file..."):
        try:
            # Process the file
            formatted_wb, processed_df = format_factory_outward_excel(uploaded_file)
            
            if processed_df is not None:
                # Show the processed data
                st.write(f"Processed data ({len(processed_df)} rows):")
                st.dataframe(processed_df)
            
        except Exception as e:
            st.error(f"Error reading file: {e}")
            formatted_wb = None
            processed_df = None
    
    if formatted_wb:
        # Save to bytes buffer for download
        buffer = BytesIO()
        formatted_wb.save(buffer)
        buffer.seek(0)
        
        # Download button
        st.success("File processed successfully!")
        st.download_button(
            label="Download Formatted Factory Outward Report",
            data=buffer,
            file_name="Factory_Outward_Report.xlsx",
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
        
        # Show debug information
        with st.expander("Debug Information"):
            try:
                # Read the original file for debugging
                debug_df = pd.read_excel(uploaded_file, engine='openpyxl', header=None)
                st.write("Original file shape:", debug_df.shape)
                st.write("First 10 rows of original file:")
                st.dataframe(debug_df.head(10))
                
                # Show column names
                st.write("Column names in uploaded file:")
                st.write(debug_df.iloc[0] if len(debug_df) > 0 else "No columns found")
            except Exception as e:
                st.write(f"Error in debug: {e}")
else:
    st.info("Please upload an Excel file (.xlsx) to get started.")

# Add instructions
with st.expander("Instructions"):
    st.markdown("""
    1. Upload an Excel file (.xlsx only) containing your Factory Outward data
    2. The app will automatically:
       - Remove all unnecessary rows and columns
       - Format the spreadsheet with proper styling
       - Add headers and footers
       - Apply appropriate column widths and row heights
       - Add borders and color coding
    3. Download the formatted Excel file
    4. The formatted file will include:
       - "Factory Outward ( SALE INVOICE ) Report Summary" header
       - Date range
       - Light blue header row with height 25
       - Yellow grand total row
       - Proper borders and text wrapping
       
    **Expected Column Names (or similar):**
    - Party Name (or any column containing "party" and "name")
    - KARAT (or any column containing "karat" or "carat")
    - Sum of Net Wt (or any column containing "net" and "weight")
    - Sum of Pg Wt (or any column containing "pg" and "weight")
    - Sum of Wastage Perc (or any column containing "wastage" and "percentage")
    - Sum of Pg Wastage Wt (or any column containing "wastage" and "weight")
    """)