"""
Brokerage ETL - Power Query Logic in Python
Replicates the exact Power Query transformation steps
"""

import pandas as pd
import os
import glob
from datetime import datetime
import re


# ============================================
# COLOR CODES FOR CONSOLE OUTPUT
# ============================================
class Colors:
    """ANSI color codes for terminal output - soft colors easy on the eyes"""
    # Text colors
    CYAN = '\033[96m'        # Light cyan - for info messages
    BLUE = '\033[94m'        # Blue - for progress
    GREEN = '\033[92m'       # Green - for success
    YELLOW = '\033[93m'      # Yellow - for warnings
    RED = '\033[91m'         # Red - for errors
    MAGENTA = '\033[95m'     # Magenta - for file paths
    
    # Bold colors
    BOLD_CYAN = '\033[1;96m'    # Bold cyan - for section headers
    BOLD_GREEN = '\033[1;92m'   # Bold green - for completion
    BOLD_YELLOW = '\033[1;93m'  # Bold yellow - for important warnings
    BOLD_WHITE = '\033[1;97m'   # Bold white - for numbers/stats
    
    # Reset
    RESET = '\033[0m'        # Reset to default
    
    @staticmethod
    def header(text):
        """Format text as a header"""
        return f"{Colors.BOLD_CYAN}{text}{Colors.RESET}"
    
    @staticmethod
    def success(text):
        """Format text as success message"""
        return f"{Colors.GREEN}{text}{Colors.RESET}"
    
    @staticmethod
    def warning(text):
        """Format text as warning"""
        return f"{Colors.YELLOW}{text}{Colors.RESET}"
    
    @staticmethod
    def error(text):
        """Format text as error"""
        return f"{Colors.RED}{text}{Colors.RESET}"
    
    @staticmethod
    def info(text):
        """Format text as info"""
        return f"{Colors.CYAN}{text}{Colors.RESET}"
    
    @staticmethod
    def path(text):
        """Format text as file path"""
        return f"{Colors.MAGENTA}{text}{Colors.RESET}"
    
    @staticmethod
    def stat(text):
        """Format text as statistic/number"""
        return f"{Colors.BOLD_WHITE}{text}{Colors.RESET}"


# ============================================
# CONFIGURATION
# ============================================
SOURCE_FOLDER = r"E:\INFIN\Master Reports\Source files ELT"
OUTPUT_FOLDER = r"E:\INFIN\Master Reports\Processed"
SEGMENT_WISE_FILE = r"E:\INFIN\Master Reports\Source files ELT\Backworking\Segment Wise.xlsx"
MASTER_REPORT_FILE = r"E:\INFIN\Master Reports\master report.xlsm"

# Supported file extensions
FILE_EXTENSIONS = ['*.xlsx', '*.xls', '*.xlsm']


def find_latest_file(folder_path):
    """Find the most recently modified Excel file in the folder."""
    print(Colors.info(f"Searching for Excel files in: {Colors.path(folder_path)}"))
    
    if not os.path.exists(folder_path):
        raise FileNotFoundError(Colors.error(f"Error: Source folder not found: {folder_path}"))
    
    # Find all Excel files
    excel_files = []
    for ext in FILE_EXTENSIONS:
        excel_files.extend(glob.glob(os.path.join(folder_path, ext)))
    
    if not excel_files:
        raise FileNotFoundError(Colors.error(f"Error: No Excel files found in: {folder_path}"))
    
    # Get the most recent file
    latest_file = max(excel_files, key=os.path.getmtime)
    modified_time = datetime.fromtimestamp(os.path.getmtime(latest_file))
    
    print(Colors.success(f"Found latest file: {Colors.path(os.path.basename(latest_file))} (Modified: {modified_time.strftime('%Y-%m-%d %H:%M:%S')})"))
    
    return latest_file


def load_excel_file(file_path):
    """Load Excel file without headers (raw data)."""
    print(Colors.info(f"\nLoading Excel file..."))
    
    try:
        # Read without headers to preserve all rows
        df = pd.read_excel(file_path, header=None)
        print(Colors.success(f"Loaded successfully: {Colors.stat(f'{df.shape[0]} rows x {df.shape[1]} columns')}"))
        return df
    except Exception as e:
        raise Exception(Colors.error(f"Error reading Excel file: {str(e)}"))


def remove_shilpi_headers(df, num_rows=2):
    """
    STEP 1: Remove first 2 rows (Shilpi report headers).
    These are system-generated header rows that need to be removed.
    """
    print(Colors.header(f"\nStep 1: Removing first {num_rows} Shilpi header rows..."))
    df_cleaned = df.iloc[num_rows:].reset_index(drop=True)
    print(Colors.success(f"Completed. Remaining: {Colors.stat(f'{df_cleaned.shape[0]} rows')}"))
    return df_cleaned


def filter_column1(df):
    """
    STEP 2: Remove rows where Column1 is null, blank, or contains '**'.
    This is equivalent to applying filter in Power Query on Column 1.
    """
    print(Colors.header(f"\nStep 2: Filtering Column 1 (removing null/blank/**)..."))
    
    initial_rows = len(df)
    
    # Convert Column 1 to string for checking
    col1 = df.iloc[:, 0].astype(str)
    
    # Keep rows where Column1 is NOT null, NOT empty, and does NOT contain **
    mask = (
        df.iloc[:, 0].notna() &  # Not null
        (col1.str.strip() != '') &  # Not blank
        (~col1.str.contains(r'\*\*', regex=True, na=False))  # No **
    )
    
    df_filtered = df[mask].reset_index(drop=True)
    
    print(Colors.success(f"Completed. Filtered out {Colors.stat(str(initial_rows - len(df_filtered)))} rows, remaining: {Colors.stat(str(len(df_filtered)))} rows"))
    
    return df_filtered


def transpose_data(df, step_name=""):
    """Transpose the DataFrame."""
    print(Colors.header(f"\n{step_name}: Transposing data..."))
    df_transposed = df.T.reset_index(drop=True)
    print(Colors.success(f"Completed. New shape: {Colors.stat(str(df_transposed.shape))}"))
    return df_transposed


def merge_columns(df):
    """
    STEP 4: Merge Column1 and Column2 with space separator.
    This combines the two header rows into one.
    """
    print(Colors.header(f"\nStep 4: Merging Column 1 and Column 2 with space separator..."))
    
    # Create a copy
    df_merged = df.copy()
    
    # Convert columns to string and handle NaN
    col1 = df_merged.iloc[:, 0].fillna('').astype(str)
    col2 = df_merged.iloc[:, 1].fillna('').astype(str)
    
    # Merge with space
    merged = col1 + ' ' + col2
    
    # Keep only the merged column and all other columns from index 2 onwards
    df_result = pd.DataFrame()
    df_result['Merged'] = merged
    
    # Add remaining columns if they exist
    if df_merged.shape[1] > 2:
        for i in range(2, df_merged.shape[1]):
            df_result[f'Column{i}'] = df_merged.iloc[:, i]
    
    print(Colors.success(f"Completed."))
    return df_result


def clean_and_trim_column(df, column_name='Merged'):
    """
    STEP 5: Clean and Trim the merged column.
    Clean: Removes extra spaces, line breaks, non-printable characters
    Trim: Removes leading/trailing spaces
    """
    print(Colors.header(f"\nStep 5: Cleaning and trimming '{column_name}' column..."))
    
    df_cleaned = df.copy()
    
    # Clean: Remove extra spaces, line breaks, etc.
    df_cleaned[column_name] = df_cleaned[column_name].str.replace(r'\s+', ' ', regex=True)
    
    # Trim: Remove leading/trailing spaces
    df_cleaned[column_name] = df_cleaned[column_name].str.strip()
    
    print(Colors.success(f"Completed."))
    return df_cleaned


def promote_first_row_as_headers(df):
    """
    STEP 7: Use first row as headers.
    This is the final step after transposing back.
    """
    print(f"\n📊 Step 7: Promoting first row as headers...")
    
    # Get first row as headers
    new_headers = df.iloc[0].astype(str).tolist()
    
    # Create new dataframe with headers
    df_with_headers = df[1:].reset_index(drop=True)
    df_with_headers.columns = new_headers
    
    # Clean column names (trim spaces)
    df_with_headers.columns = df_with_headers.columns.str.strip()
    
    print(f"✓ Headers set: {list(df_with_headers.columns)}")
    print(f"✓ Final shape: {df_with_headers.shape}")
    print(f"✓ First row sample data:")
    print(df_with_headers.head(1).to_string())
    
    return df_with_headers


def unpivot_columns(df):
    """
    STEP 8: Unpivot columns from 'NSE-Turnover Jobbing' to the last 'ALL Brokerage' column.
    Keeps first columns up to and including Month Year as identifiers.
    Unpivots all value columns (NSE-Turnover Jobbing onwards).
    This is equivalent to 'Unpivot Only Selected Columns' in Power Query.
    """
    print(Colors.header(f"\nStep 8: Unpivoting value columns..."))
    
    # Get column names
    columns = list(df.columns)
    
    # Find the Month Year column
    month_year_idx = None
    for idx, col in enumerate(columns):
        if 'month' in col.lower() and 'year' in col.lower():
            month_year_idx = idx
            break
    
    if month_year_idx is None:
        print(Colors.warning(f"Warning: Could not find 'Month Year' column. Using first 3 columns as ID."))
        month_year_idx = 2  # Fallback
    
    # ID columns: Everything up to and including Month Year
    id_cols = columns[:month_year_idx + 1]
    
    # Columns to unpivot: Everything after Month Year
    value_cols = columns[month_year_idx + 1:]
    
    print(Colors.info(f"ID columns: {', '.join(id_cols)}"))
    print(Colors.info(f"Unpivoting {Colors.stat(str(len(value_cols)))} value columns"))
    
    if len(value_cols) == 0:
        print(Colors.warning(f"Warning: No columns to unpivot!"))
        return df
    
    # Perform unpivot (melt in pandas)
    df_unpivoted = pd.melt(
        df,
        id_vars=id_cols,
        value_vars=value_cols,
        var_name='Attribute',
        value_name='Value'
    )
    
    # Sort by ID columns to group all rows of same client together
    df_unpivoted = df_unpivoted.sort_values(by=id_cols).reset_index(drop=True)
    
    print(Colors.success(f"Completed. New shape: {Colors.stat(f'{df_unpivoted.shape[0]} rows x {df_unpivoted.shape[1]} columns')}"))
    print(Colors.info(f"Unique attributes created: {Colors.stat(str(len(df_unpivoted['Attribute'].unique())))}"))
    
    return df_unpivoted


def filter_totals(df):
    """
    STEP 9: Filter out rows containing 'Total' or 'All' in the 4th column (Attribute column).
    This removes summary rows that would cause double-counting.
    """
    print(f"\n🔍 Step 9: Filtering out 'Total' and 'All' from Attribute column...")
    
    # Get column names
    columns = list(df.columns)
    
    # The 4th column (index 3) after unpivot should be 'Attribute'
    # But we need to check the actual column position
    # After unpivot: [Col1, Col2, Col3, MonthYear, Attribute, Value]
    # So Attribute is the 5th column (index 4)
    
    # Let's use the 'Attribute' column name if it exists
    if 'Attribute' in df.columns:
        filter_column = 'Attribute'
    else:
        # Fallback to 5th column (index 4)
        filter_column = columns[4] if len(columns) > 4 else columns[-2]
    
    print(f"  Filtering column: {filter_column}")
    
    initial_rows = len(df)
    
    # Convert to string and filter out rows containing 'Total' or 'All'
    col_data = df[filter_column].astype(str)
    
    mask = (
        ~col_data.str.contains('Total', case=False, na=False) &
        ~col_data.str.contains('All', case=False, na=False)
    )
    
    df_filtered = df[mask].reset_index(drop=True)
    
    removed_rows = initial_rows - len(df_filtered)
    print(f"✓ Removed {removed_rows} rows containing 'Total' or 'All'")
    print(f"✓ Remaining rows: {len(df_filtered)}")
    
    return df_filtered


def duplicate_month_year_column(df):
    """
    STEP 10: Duplicate the Month Year column and place it next to the original.
    After unpivot, Month Year is the 4th column (before Attribute and Value).
    Preserves the original date values in both columns.
    """
    print(Colors.header(f"\nStep 10: Duplicating 'Month Year' column..."))
    
    columns = list(df.columns)
    
    # Find Month Year column - look for column containing "Month Year" in name
    month_year_col = None
    month_year_idx = None
    
    for idx, col in enumerate(columns):
        if 'month' in col.lower() and 'year' in col.lower() and 'copy' not in col.lower():
            month_year_col = col
            month_year_idx = idx
            break
    
    if month_year_col is None:
        # Fallback: use 4th column (index 3)
        month_year_idx = 3
        month_year_col = columns[3]
    
    # Create a copy
    df_copy = df.copy()
    
    # Insert the duplicate right after the Month Year column
    insert_position = month_year_idx + 1
    df_copy.insert(insert_position, f"{month_year_col} - Copy", df_copy[month_year_col].copy())
    
    print(Colors.success(f"Completed. New column '{month_year_col} - Copy' added at position {insert_position}"))
    
    return df_copy


def transform_to_month_name(df):
    """
    STEP 11: Transform original Month Year column to show month name.
    Right click -> Transform -> Month -> Name of Month
    Converts date to month name (e.g., 'January', 'February', 'September', etc.)
    """
    print(Colors.header(f"\nStep 11: Transforming 'Month Year' to month name..."))
    
    columns = list(df.columns)
    
    # Find the Month Year column (not the Copy)
    month_year_col = None
    for col in columns:
        if 'month' in col.lower() and 'year' in col.lower() and 'copy' not in col.lower():
            month_year_col = col
            break
    
    if month_year_col is None:
        print(f"Warning: Could not find Month Year column")
        return df
    
    print(f"  Transforming column: '{month_year_col}'")
    print(f"  Sample values before: {df[month_year_col].head(3).tolist()}")
    print(f"  Data type before: {df[month_year_col].dtype}")
    
    # Convert to datetime and extract month name
    try:
        # Try MMM-YYYY format (e.g., Sep-2025, Jan-2024)
        df[month_year_col] = pd.to_datetime(df[month_year_col], format='%b-%Y', errors='coerce')
        
        # If that didn't work, try other formats
        if df[month_year_col].isna().all():
            print(f"  Trying %B-%Y format (e.g., September-2025)...")
            df[month_year_col] = pd.to_datetime(df[month_year_col], format='%B-%Y', errors='coerce')
        
        if df[month_year_col].isna().all():
            print(f"  Trying DD-MM-YYYY format...")
            df[month_year_col] = pd.to_datetime(df[month_year_col], format='%d-%m-%Y', errors='coerce')
        
        if df[month_year_col].isna().all():
            print(f"  Trying generic date parser...")
            df[month_year_col] = pd.to_datetime(df[month_year_col], errors='coerce')
        
        # Extract full month name
        df[month_year_col] = df[month_year_col].dt.strftime('%B')  # Full month name
        
        print(f"Completed. Converted to month names")
    except Exception as e:
        print(f"Warning: Could not convert to month names: {e}")
    
    return df


def transform_to_year(df):
    """
    STEP 12: Transform 'Month Year - Copy' column to show year as TEXT.
    Right click -> Transform -> Year -> Year
    Then change data type to TEXT.
    Extracts year from date and converts to text format.
    """
    print(Colors.header(f"\nStep 12: Transforming 'Month Year - Copy' to year (TEXT)..."))
    
    columns = list(df.columns)
    
    # Find the Month Year - Copy column
    month_year_copy_col = None
    for col in columns:
        if 'month' in col.lower() and 'year' in col.lower() and 'copy' in col.lower():
            month_year_copy_col = col
            break
    
    if month_year_copy_col is None:
        print(f"Warning: Could not find Month Year - Copy column")
        return df
    
    print(f"  Transforming column: '{month_year_copy_col}'")
    print(f"  Sample values before: {df[month_year_copy_col].head(3).tolist()}")
    print(f"  Data type before: {df[month_year_copy_col].dtype}")
    
    # Convert to datetime and extract year as text
    try:
        # Try MMM-YYYY format (e.g., Sep-2025, Jan-2024)
        df[month_year_copy_col] = pd.to_datetime(df[month_year_copy_col], format='%b-%Y', errors='coerce')
        
        # If that didn't work, try other formats
        if df[month_year_copy_col].isna().all():
            print(f"  Trying %B-%Y format (e.g., September-2025)...")
            df[month_year_copy_col] = pd.to_datetime(df[month_year_copy_col], format='%B-%Y', errors='coerce')
        
        if df[month_year_copy_col].isna().all():
            print(f"  Trying DD-MM-YYYY format...")
            df[month_year_copy_col] = pd.to_datetime(df[month_year_copy_col], format='%d-%m-%Y', errors='coerce')
        
        if df[month_year_copy_col].isna().all():
            print(f"  Trying generic date parser...")
            df[month_year_copy_col] = pd.to_datetime(df[month_year_copy_col], errors='coerce')
        
        # Extract year and convert to TEXT format
        df[month_year_copy_col] = df[month_year_copy_col].dt.year.astype(str)
        
        print(f"Completed. Converted to year (TEXT format)")
    except Exception as e:
        print(f"Warning: Could not convert to year: {e}")
    
    return df


def add_month_custom_column(df):
    """
    STEP 13: Add custom column 'month' with formula:
    Text.Start([Month Year], 3) & "'" & Text.End([Month Year - Copy], 2)
    
    This creates a short format like "Jan'24" or "Sep'25"
    """
    print(Colors.header(f"\nStep 13: Adding custom 'month' column..."))
    
    columns = list(df.columns)
    
    # Find Month Year column (contains month name like "September")
    month_year_col = None
    for col in columns:
        if 'month' in col.lower() and 'year' in col.lower() and 'copy' not in col.lower():
            month_year_col = col
            break
    
    # Find Month Year - Copy column (contains year like "2025")
    month_year_copy_col = None
    for col in columns:
        if 'month' in col.lower() and 'year' in col.lower() and 'copy' in col.lower():
            month_year_copy_col = col
            break
    
    if month_year_col is None or month_year_copy_col is None:
        print(f"Warning: Could not find Month Year columns")
        return df
    
    print(f"  Using column for month: '{month_year_col}'")
    print(f"  Sample values: {df[month_year_col].head(3).tolist()}")
    print(f"  Using column for year: '{month_year_copy_col}'")
    print(f"  Sample values: {df[month_year_copy_col].head(3).tolist()}")
    print(f"  Formula: First 3 chars of '{month_year_col}' + \"'\" + Last 2 chars of '{month_year_copy_col}'")
    
    # Create custom column
    # Get first 3 characters of Month Year (month name like "September" -> "Sep")
    month_short = df[month_year_col].astype(str).str[:3]
    
    # Get last 2 characters of Year (e.g., '25' from '2025')
    year_short = df[month_year_copy_col].astype(str).str[-2:]
    
    # Combine with apostrophe
    df['month'] = month_short + "'" + year_short
    
    print(f"Completed. Custom column 'month' added")
    
    return df


def reorganize_columns(df):
    """
    STEP 14: Remove Month Year and Month Year - Copy columns.
    Move the 'month' column to 3rd position (after Client Name).
    """
    print(Colors.header(f"\nStep 14: Reorganizing columns..."))
    
    columns = list(df.columns)
    
    # Find columns to remove
    cols_to_remove = []
    for col in columns:
        if 'month' in col.lower() and 'year' in col.lower():
            cols_to_remove.append(col)
    
    # Remove Month Year and Month Year - Copy columns
    df_cleaned = df.drop(columns=cols_to_remove)
    
    # Get remaining columns
    remaining_cols = list(df_cleaned.columns)
    
    # Move 'month' column to position 2 (3rd position, after Client Code and Client Name)
    if 'month' in remaining_cols:
        # Remove 'month' from its current position
        remaining_cols.remove('month')
        
        # Insert 'month' at position 2 (3rd position: 0=Client Code, 1=Client Name, 2=month)
        remaining_cols.insert(2, 'month')
        
        # Reorder dataframe
        df_cleaned = df_cleaned[remaining_cols]
    
    print(Colors.success(f"Completed. Removed {Colors.stat(str(len(cols_to_remove)))} date columns, moved 'month' to position 3"))
    print(Colors.info(f"Final shape: {Colors.stat(f'{df_cleaned.shape[0]} rows x {df_cleaned.shape[1]} columns')}"))
    
    return df_cleaned


def save_output(df, output_folder, original_filename):
    """Save the cleaned DataFrame to Excel."""
    print(f"\n💾 Saving output...")
    
    # Create output folder if it doesn't exist
    os.makedirs(output_folder, exist_ok=True)
    
    # Generate output filename
    timestamp = datetime.now().strftime('%Y%m%d')
    output_filename = f"Part1_Cleaned_{timestamp}.xlsx"
    output_path = os.path.join(output_folder, output_filename)
    
    # Save to Excel with formatting (Power Query "Close & Load" style)
    print(f"Applying formatting...")
    
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    
    # First save the basic data
    df.to_excel(output_path, index=False, engine='openpyxl', sheet_name='Sheet1')
    
    # Load the workbook to apply formatting
    wb = load_workbook(output_path)
    ws = wb.active
    
    # Apply header formatting (bold, colored background)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='left', vertical='center')
    
    # Add alternating row colors (light blue for even rows)
    alt_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
        if row_idx % 2 == 0:  # Even rows
            for cell in row:
                cell.fill = alt_fill
    
    # Auto-size columns based on content
    for column in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        
        adjusted_width = min(max_length + 2, 50)  # Cap at 50 to avoid super wide columns
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Add auto-filter to header row
    ws.auto_filter.ref = ws.dimensions
    
    # Freeze the header row
    ws.freeze_panes = 'A2'
    
    # Save the formatted workbook
    wb.save(output_path)
    wb.close()
    
    print(Colors.success(f"File saved: {Colors.path(output_filename)}"))
    print(Colors.info(f"Location: {Colors.path(output_path)}"))
    print(Colors.info(f"Records: {Colors.stat(f'{df.shape[0]} rows, {df.shape[1]} columns')}\n"))
    
    return output_path


def run_etl():
    """
    Main ETL pipeline - Replicates Power Query transformations.
    
    PART 1 - Header Preparation:
    1. Remove first 2 rows (Shilpi headers)
    2. Filter Column 1 (remove null/blank/**)
    3. Transpose
    4. Merge Column1 and Column2 with space
    5. Clean and Trim
    6. Transpose back
    7. Use first row as headers
    8. Unpivot columns after Month Year (4th column)
    9. Filter out 'Total' and 'All' from Attribute column
    10. Duplicate Month Year column
    11. Transform Month Year to month name
    12. Transform Month Year Copy to year (TEXT)
    13. Add custom 'month' column (e.g., "Jan'24")
    14. Remove Month Year columns and move 'month' to position 3
    """
    print("=" * 60)
    print("🚀 BROKERAGE ETL - POWER QUERY LOGIC")
    print("=" * 60)
    
    try:
        # Find latest file
        input_file = find_latest_file(SOURCE_FOLDER)
        
        # Load Excel file
        df = load_excel_file(input_file)
        
        print("\n" + "=" * 60)
        print("📋 PART 1: HEADER PREPARATION")
        print("=" * 60)
        
        # Step 1: Remove first 2 rows (Shilpi headers)
        df = remove_shilpi_headers(df, num_rows=2)
        
        # Step 2: Filter Column1 (remove null/blank/**)
        df = filter_column1(df)
        
        # Step 3: Transpose
        df = transpose_data(df, step_name="Step 3")
        
        # Step 4: Merge Column1 and Column2
        df = merge_columns(df)
        
        # Step 5: Clean and Trim
        df = clean_and_trim_column(df, column_name='Merged')
        
        # Step 6: Transpose back
        df = transpose_data(df, step_name="Step 6")
        
        # Step 7: Use first row as headers
        df = promote_first_row_as_headers(df)
        
        # Step 8: Unpivot columns after Month Year (4th column)
        df = unpivot_columns(df)
        
        # Step 9: Filter out 'Total' and 'All'
        df = filter_totals(df)
        
        # Step 10: Duplicate Month Year column
        df = duplicate_month_year_column(df)
        
        # Step 11: Transform Month Year to month name
        df = transform_to_month_name(df)
        
        # Step 12: Transform Month Year Copy to year (TEXT)
        df = transform_to_year(df)
        
        # Step 13: Add custom 'month' column
        df = add_month_custom_column(df)
        
        # Step 14: Remove Month Year columns and reorganize
        df = reorganize_columns(df)
        
        # Save output
        output_file = save_output(df, OUTPUT_FOLDER, input_file)
        
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        print(Colors.BOLD_GREEN + "PART 1 COMPLETED SUCCESSFULLY" + Colors.RESET)
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        print(Colors.info(f"Input:  {Colors.path(os.path.basename(input_file))}"))
        print(Colors.success(f"Output: {Colors.path(os.path.basename(output_file))}"))
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        
        return output_file
        
    except Exception as e:
        print("\n" + Colors.RED + "=" * 60 + Colors.RESET)
        print(Colors.error("PART 1 FAILED"))
        print(Colors.RED + "=" * 60 + Colors.RESET)
        print(Colors.error(f"Error: {str(e)}"))
        print(Colors.warning(f"Error Type: {type(e).__name__}"))
        print(Colors.RED + "=" * 60 + Colors.RESET)
        raise


# ============================================
# PART 2: SEGMENT WISE LOOKUP
# ============================================

def load_segment_wise_master():
    """
    Load the Segment Wise master file for lookup operations.
    
    Returns:
        pd.DataFrame: Segment Wise master data
    """
    print(f"\n📂 Loading Segment Wise master file...")
    print(f"  Path: {SEGMENT_WISE_FILE}")
    
    if not os.path.exists(SEGMENT_WISE_FILE):
        raise FileNotFoundError(f"❌ Segment Wise file not found: {SEGMENT_WISE_FILE}")
    
    try:
        df_master = pd.read_excel(SEGMENT_WISE_FILE)
        print(f"✓ Segment Wise loaded successfully")
        print(f"✓ Shape: {df_master.shape}")
        print(f"✓ Columns: {list(df_master.columns)}")
        
        return df_master
    except Exception as e:
        raise Exception(f"❌ Error reading Segment Wise file: {str(e)}")


def merge_with_segment_wise(df_cleaned, df_master):
    """
    Perform LEFT JOIN between cleaned brokerage data and Segment Wise master.
    
    Args:
        df_cleaned: Cleaned brokerage data from Part 1
        df_master: Segment Wise master data
        
    Returns:
        pd.DataFrame: Merged data
    """
    print(f"\n🔗 Merging with Segment Wise (LEFT JOIN)...")
    
    # Show columns before merge
    print(f"  Cleaned data columns: {list(df_cleaned.columns)}")
    print(f"  Master data columns: {list(df_master.columns)}")
    print(f"  Cleaned data rows: {len(df_cleaned)}")
    
    # Perform LEFT JOIN
    # Join cleaned data 'Attribute' with master 'In brokerage sheet'
    df_merged = pd.merge(
        df_cleaned,
        df_master,
        left_on='Attribute',
        right_on='In brokerage sheet',
        how='left',
        suffixes=('', '_master')
    )
    
    print(f"✓ Merge completed")
    print(f"✓ Merged data rows: {len(df_merged)}")
    
    # Count matches (where any column from master is not null)
    master_cols = [col for col in df_master.columns if col != 'In brokerage sheet']
    if master_cols:
        matched = df_merged[master_cols[0]].notna().sum()
        unmatched = df_merged[master_cols[0]].isna().sum()
        print(f"✓ Matched rows: {matched}")
        print(f"✓ Unmatched rows: {unmatched}")
    
    # Show all columns after merge
    print(f"✓ Columns after merge: {list(df_merged.columns)}")
    
    return df_merged


def remove_attribute_columns(df):
    """
    Remove the Attribute and 'In brokerage sheet' columns after merge is complete.
    Also move the 'Value' column to the end.
    
    Args:
        df: Merged dataframe
        
    Returns:
        pd.DataFrame: Cleaned dataframe without Attribute columns and Value moved to end
    """
    print(Colors.header(f"\nRemoving Attribute columns and reorganizing..."))
    
    cols_to_remove = []
    
    # Remove 'Attribute' column
    if 'Attribute' in df.columns:
        cols_to_remove.append('Attribute')
    
    # Remove 'In brokerage sheet' column
    if 'In brokerage sheet' in df.columns:
        cols_to_remove.append('In brokerage sheet')
    
    # Remove any other attribute-related columns if needed
    for col in df.columns:
        if 'attribute' in col.lower() and 'distribution' in col.lower():
            cols_to_remove.append(col)
    
    if cols_to_remove:
        df = df.drop(columns=cols_to_remove)
        print(Colors.success(f"Removed columns: {', '.join(cols_to_remove)}"))
    
    # Move 'Value' column to the end
    if 'Value' in df.columns:
        cols = [col for col in df.columns if col != 'Value']
        cols.append('Value')
        df = df[cols]
        print(Colors.success(f"Moved 'Value' column to end"))
    
    print(Colors.info(f"Final column order: {', '.join(list(df.columns))}"))
    
    return df


def save_segment_wise_output(df, original_input_file):
    """
    Save the final output with Segment Wise data.
    Creates an Excel file with formatted table.
    
    Args:
        df: Final merged dataframe
        original_input_file: Original input filename for naming
        
    Returns:
        str: Path to saved file
    """
    print(Colors.header(f"\nSaving Segment Wise output..."))
    
    # Generate output filename
    timestamp = datetime.now().strftime('%Y%m%d')
    output_filename = f"Part2_SegmentWise_{timestamp}.xlsx"
    output_path = os.path.join(OUTPUT_FOLDER, output_filename)
    
    # Create output folder if needed
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    
    # Save to Excel with formatting
    print(f"Applying formatting...")
    
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    
    # Save with sheet name "Segment Wise"
    df.to_excel(output_path, index=False, engine='openpyxl', sheet_name='Segment Wise')
    
    # Load and format
    wb = load_workbook(output_path)
    ws = wb.active
    
    # Header formatting
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='left', vertical='center')
    
    # Alternating row colors
    alt_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
        if row_idx % 2 == 0:
            for cell in row:
                cell.fill = alt_fill
    
    # Auto-size columns
    for column in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Add filters and freeze panes
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A2'
    
    wb.save(output_path)
    wb.close()
    
    print(Colors.success(f"File saved: {Colors.path(output_filename)}"))
    print(Colors.info(f"Sheet: Segment Wise"))
    print(Colors.info(f"Location: {Colors.path(output_path)}"))
    print(Colors.info(f"Records: {Colors.stat(f'{df.shape[0]} rows, {df.shape[1]} columns')}\n"))
    
    return output_path


def run_segment_wise_etl(input_file):
    """
    PART 2: Segment Wise Lookup Pipeline
    
    Takes the cleaned output from Part 1 and:
    1. Loads the Segment Wise master file
    2. Performs LEFT JOIN on Attribute column
    3. Removes Attribute column
    4. Saves as "Segment Wise" sheet
    
    Args:
        input_file: Path to cleaned file from Part 1
        
    Returns:
        str: Path to final output file
    """
    print("\n" + Colors.BOLD_CYAN + "=" * 60 + Colors.RESET)
    print(Colors.header("PART 2: SEGMENT WISE LOOKUP"))
    print(Colors.BOLD_CYAN + "=" * 60 + Colors.RESET)
    
    try:
        # Load cleaned data from Part 1
        print(Colors.info(f"\nLoading cleaned data from Part 1..."))
        print(Colors.info(f"File: {Colors.path(input_file)}"))
        df_cleaned = pd.read_excel(input_file)
        print(Colors.success(f"Loaded: {Colors.stat(f'{df_cleaned.shape[0]} rows x {df_cleaned.shape[1]} columns')}"))
        
        # Load Segment Wise master file
        df_master = load_segment_wise_master()
        
        # Merge data (LEFT JOIN)
        df_merged = merge_with_segment_wise(df_cleaned, df_master)
        
        # Remove Attribute column
        df_final = remove_attribute_columns(df_merged)
        
        # Save output
        output_file = save_segment_wise_output(df_final, input_file)
        
        print("\n" + Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        print(Colors.BOLD_GREEN + "PART 2: SEGMENT WISE COMPLETED SUCCESSFULLY" + Colors.RESET)
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        print(Colors.info(f"Input:  {Colors.path(os.path.basename(input_file))}"))
        print(Colors.success(f"Output: {Colors.path(os.path.basename(output_file))}"))
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        
        return output_file
        
    except Exception as e:
        print("\n" + Colors.RED + "=" * 60 + Colors.RESET)
        print(Colors.error("PART 2: SEGMENT WISE FAILED"))
        print(Colors.RED + "=" * 60 + Colors.RESET)
        print(Colors.error(f"Error: {str(e)}"))
        print(Colors.warning(f"Error Type: {type(e).__name__}"))
        print(Colors.RED + "=" * 60 + Colors.RESET)
        raise


# ============================================
# PART 3: MASTER REFERRAL MERGE
# ============================================

def load_master_referral_table():
    """
    Load the Master Referral table from Master Report.xlsm file.
    
    Returns:
        pd.DataFrame: Master Referral data
    """
    print(Colors.info(f"\nLoading Master Referral table..."))
    print(Colors.info(f"File: {Colors.path(MASTER_REPORT_FILE)}"))
    
    if not os.path.exists(MASTER_REPORT_FILE):
        raise FileNotFoundError(Colors.error(f"Error: Master Report file not found: {MASTER_REPORT_FILE}"))
    
    try:
        # First, get all sheet names to find the correct one
        xl_file = pd.ExcelFile(MASTER_REPORT_FILE)
        available_sheets = xl_file.sheet_names
        print(Colors.info(f"Available sheets: {', '.join(available_sheets)}"))
        
        # Try different possible sheet names
        possible_names = ['Master Referral', 'Master Referal', 'Master referal', 'MasterReferral', 'master referral']
        sheet_name = None
        
        for name in possible_names:
            if name in available_sheets:
                sheet_name = name
                break
        
        if sheet_name is None:
            raise ValueError(Colors.error(f"Could not find Master Referral sheet. Available sheets: {', '.join(available_sheets)}"))
        
        print(Colors.info(f"Using sheet: '{sheet_name}'"))
        
        # Read the Master Referral sheet from the xlsm file
        df_master_referral = pd.read_excel(MASTER_REPORT_FILE, sheet_name=sheet_name)
        print(Colors.success(f"Loaded successfully: {Colors.stat(f'{df_master_referral.shape[0]} rows x {df_master_referral.shape[1]} columns')}"))
        print(Colors.info(f"Columns: {', '.join(list(df_master_referral.columns)[:5])}..."))
        return df_master_referral
    except Exception as e:
        raise Exception(Colors.error(f"Error reading Master Referral table: {str(e)}"))


def merge_with_master_referral(df_segment_wise, df_master_referral):
    """
    Merge Segment Wise data with Master Referral data using LEFT OUTER JOIN on Client Code.
    
    Args:
        df_segment_wise: Segment Wise data from Part 2
        df_master_referral: Master Referral data
        
    Returns:
        pd.DataFrame: Merged data
    """
    print(Colors.header(f"\nMerging with Master Referral (LEFT OUTER JOIN)..."))
    print(Colors.info(f"Merge key: Client Code"))
    
    # Perform LEFT OUTER JOIN on Client Code
    df_merged = pd.merge(
        df_segment_wise,
        df_master_referral,
        on='Client Code',
        how='left',
        suffixes=('', '_master_ref')
    )
    
    # Count matches
    # Check if any column from master referral has non-null values (excluding Client Code)
    master_ref_cols = [col for col in df_master_referral.columns if col != 'Client Code']
    if master_ref_cols:
        matched = df_merged[master_ref_cols[0]].notna().sum()
        unmatched = df_merged[master_ref_cols[0]].isna().sum()
        print(Colors.success(f"Completed. Matched: {Colors.stat(str(matched))} rows, Unmatched: {Colors.stat(str(unmatched))} rows"))
    
    print(Colors.info(f"Columns after merge: {df_merged.shape[1]} columns"))
    
    return df_merged


def rename_master_referral_columns(df):
    """
    Remove 'Client Name_master_ref' column that comes from the merge.
    Note: Referral columns (Ref_Code1, Ref_Name1, Self, Ref_Code1 % share, Is ref_code1 RM?) 
    don't have prefixes because they're from the right table in merge.
    
    Args:
        df: Merged dataframe
        
    Returns:
        pd.DataFrame: Dataframe with Client Name_master_ref removed
    """
    print(Colors.header(f"\nCleaning merged columns..."))
    
    # Remove Client Name_master_ref column if it exists
    if 'Client Name_master_ref' in df.columns:
        df = df.drop(columns=['Client Name_master_ref'])
        print(Colors.success(f"Removed 'Client Name_master_ref' column"))
    else:
        print(Colors.info(f"'Client Name_master_ref' column not found"))
    
    return df


def reorder_master_referral_columns(df):
    """
    Reorder columns to place 4 referral columns after 'month' column.
    Final order: Client Code, Client Name, month, [4 ref columns], [Segment-EQ columns], Value, Is ref_code1 RM?
    Position D-G: Ref_Code1, Ref_Name1, Self, Ref_Code1 % share
    Position M: Value (after Delv/Jobbing)
    Position N: Is ref_code1 RM? (at the end)
    
    Args:
        df: Dataframe with Master Referral columns
        
    Returns:
        pd.DataFrame: Dataframe with reordered columns
    """
    print(Colors.header(f"\nReordering columns..."))
    
    # Columns that should come after 'month' (in this order)
    ref_columns = ['Ref_Code1', 'Ref_Name1', 'Self', 'Ref_Code1 % share']
    
    # Get all columns
    all_columns = list(df.columns)
    
    # Find the 4 referral columns that exist
    existing_ref_cols = [col for col in ref_columns if col in all_columns]
    
    # Build the new column order
    # Start with Client Code, Client Name, month
    new_column_order = ['Client Code', 'Client Name', 'month']
    
    # Add the 4 referral columns
    new_column_order.extend(existing_ref_cols)
    
    # Add Segment-related columns (Segment, Exchange, EQ/DERV, Brok/Turnover, Delv/Jobbing)
    segment_cols = ['Segment', 'Exchange', 'EQ/DERV', 'Brok/Turnover', 'Delv/Jobbing']
    for col in segment_cols:
        if col in all_columns:
            new_column_order.append(col)
    
    # Add Value column
    if 'Value' in all_columns:
        new_column_order.append('Value')
    
    # Add 'Is ref_code1 RM?' at the end
    if 'Is ref_code1 RM?' in all_columns:
        new_column_order.append('Is ref_code1 RM?')
    
    # Add any remaining columns that we haven't placed yet
    for col in all_columns:
        if col not in new_column_order:
            new_column_order.append(col)
    
    df = df[new_column_order]
    
    print(Colors.success(f"Reordered columns:"))
    print(Colors.info(f"  4 referral columns after 'month': {', '.join(existing_ref_cols)}"))
    print(Colors.info(f"  Value at position M (after Delv/Jobbing)"))
    print(Colors.info(f"  'Is ref_code1 RM?' at position N (end)"))
    print(Colors.info(f"\nFinal column order: {', '.join(new_column_order)}"))
    
    return df


def save_master_referral_output(df, original_input_file):
    """
    Save the final output with Master Referral data.
    
    Args:
        df: Final merged dataframe with Master Referral
        original_input_file: Original input filename for naming
        
    Returns:
        str: Path to saved file
    """
    print(Colors.header(f"\nSaving Master Referral output..."))
    
    # Generate output filename
    timestamp = datetime.now().strftime('%Y%m%d')
    output_filename = f"Part3_MasterReferral_{timestamp}.xlsx"
    output_path = os.path.join(OUTPUT_FOLDER, output_filename)
    
    # Create output folder if needed
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    
    # Save to Excel with formatting
    print(Colors.info(f"Applying formatting..."))
    
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    
    # Save with sheet name "Master Referral"
    df.to_excel(output_path, index=False, engine='openpyxl', sheet_name='Master Referral')
    
    # Load and format
    wb = load_workbook(output_path)
    ws = wb.active
    
    # Header formatting
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='left', vertical='center')
    
    # Alternating row colors
    alt_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
        if row_idx % 2 == 0:
            for cell in row:
                cell.fill = alt_fill
    
    # Auto-size columns
    for column in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Add filters and freeze panes
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A2'
    
    wb.save(output_path)
    wb.close()
    
    print(Colors.success(f"File saved: {Colors.path(output_filename)}"))
    print(Colors.info(f"Sheet: Master Referral"))
    print(Colors.info(f"Location: {Colors.path(output_path)}"))
    print(Colors.info(f"Records: {Colors.stat(f'{df.shape[0]} rows, {df.shape[1]} columns')}\n"))
    
    return output_path


def run_master_referral_etl(input_file):
    """
    PART 3: Master Referral Merge Pipeline
    
    Takes the Segment Wise output from Part 2 and:
    1. Loads the Master Referral table from Master Report.xlsm
    2. Performs LEFT OUTER JOIN on Client Code
    3. Expands the Master Referral columns (automatic with merge)
    4. Renames 4 specific columns (removes 'Master Referral.' prefix)
    5. Reorders columns (places 4 ref columns after 'month')
    6. Saves as "Master Referral" sheet
    
    Args:
        input_file: Path to Segment Wise file from Part 2
        
    Returns:
        str: Path to final output file
    """
    print("\n" + Colors.BOLD_CYAN + "=" * 60 + Colors.RESET)
    print(Colors.header("PART 3: MASTER REFERRAL MERGE"))
    print(Colors.BOLD_CYAN + "=" * 60 + Colors.RESET)
    
    try:
        # Load Segment Wise data from Part 2
        print(Colors.info(f"\nLoading Segment Wise data from Part 2..."))
        print(Colors.info(f"File: {Colors.path(input_file)}"))
        df_segment_wise = pd.read_excel(input_file)
        print(Colors.success(f"Loaded: {Colors.stat(f'{df_segment_wise.shape[0]} rows x {df_segment_wise.shape[1]} columns')}"))
        
        # Load Master Referral table
        df_master_referral = load_master_referral_table()
        
        # Merge data (LEFT OUTER JOIN on Client Code)
        df_merged = merge_with_master_referral(df_segment_wise, df_master_referral)
        
        # Rename specific columns (remove 'Master Referral.' prefix from 4 columns)
        df_renamed = rename_master_referral_columns(df_merged)
        
        # Reorder columns (place 4 ref columns after 'month')
        df_final = reorder_master_referral_columns(df_renamed)
        
        # Save output
        output_file = save_master_referral_output(df_final, input_file)
        
        print("\n" + Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        print(Colors.BOLD_GREEN + "PART 3: MASTER REFERRAL COMPLETED SUCCESSFULLY" + Colors.RESET)
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        print(Colors.info(f"Input:  {Colors.path(os.path.basename(input_file))}"))
        print(Colors.success(f"Output: {Colors.path(os.path.basename(output_file))}"))
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        
        return output_file
        
    except Exception as e:
        print("\n" + Colors.RED + "=" * 60 + Colors.RESET)
        print(Colors.error("PART 3: MASTER REFERRAL FAILED"))
        print(Colors.RED + "=" * 60 + Colors.RESET)
        print(Colors.error(f"Error: {str(e)}"))
        print(Colors.warning(f"Error Type: {type(e).__name__}"))
        print(Colors.RED + "=" * 60 + Colors.RESET)
        raise


if __name__ == "__main__":
    try:
        # PART 1: Data Cleaning
        print(Colors.header("Starting PART 1: Data Cleaning..."))
        part1_output = run_etl()
        print(Colors.success(f"\nPart 1 completed: {Colors.path(part1_output)}"))
        
        # PART 2: Segment Wise Lookup
        print("\n" + Colors.BOLD_CYAN + "=" * 60 + Colors.RESET)
        print(Colors.header("Starting PART 2: Segment Wise Lookup..."))
        print(Colors.BOLD_CYAN + "=" * 60 + Colors.RESET)
        part2_output = run_segment_wise_etl(part1_output)
        
        # PART 3: Master Referral Merge
        print("\n" + Colors.BOLD_CYAN + "=" * 60 + Colors.RESET)
        print(Colors.header("Starting PART 3: Master Referral Merge..."))
        print(Colors.BOLD_CYAN + "=" * 60 + Colors.RESET)
        part3_output = run_master_referral_etl(part2_output)
        
        # Final summary
        print("\n" + Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        print(Colors.BOLD_GREEN + "COMPLETE ETL PIPELINE FINISHED" + Colors.RESET)
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        print(Colors.success(f"Part 1 (Cleaned): {Colors.path(part1_output)}"))
        print(Colors.success(f"Part 2 (Segment Wise): {Colors.path(part2_output)}"))
        print(Colors.success(f"Part 3 (Master Referral): {Colors.path(part3_output)}"))
        print(Colors.BOLD_GREEN + "=" * 60 + Colors.RESET)
        
    except Exception as e:
        print(Colors.error(f"\nPipeline failed. Error: {str(e)}"))
        exit(1)
