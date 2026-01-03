"""
PART 1: Brokerage Data Cleaning
Cleans and transforms raw Shilpi brokerage exports
"""

import pandas as pd
import os
import glob
from datetime import datetime
import re


# ============================================
# CONFIGURATION
# ============================================
SOURCE_FOLDER = r"E:\INFIN\Master Reports\Source files ELT"
OUTPUT_FOLDER = r"E:\INFIN\Master Reports\Processed"

# Supported file extensions
FILE_EXTENSIONS = ['*.xlsx', '*.xls', '*.xlsm']


def find_latest_file(folder_path):
    """Find the most recently modified Excel file in the folder."""
    print(f"🔍 Searching for Excel files in: {folder_path}")
    
    if not os.path.exists(folder_path):
        raise FileNotFoundError(f"❌ Source folder not found: {folder_path}")
    
    # Find all Excel files
    excel_files = []
    for ext in FILE_EXTENSIONS:
        excel_files.extend(glob.glob(os.path.join(folder_path, ext)))
    
    if not excel_files:
        raise FileNotFoundError(f"❌ No Excel files found in: {folder_path}")
    
    # Get the most recent file
    latest_file = max(excel_files, key=os.path.getmtime)
    modified_time = datetime.fromtimestamp(os.path.getmtime(latest_file))
    
    print(f"✓ Found latest file: {os.path.basename(latest_file)}")
    print(f"  Modified: {modified_time.strftime('%Y-%m-%d %H:%M:%S')}")
    
    return latest_file


def load_excel_file(file_path):
    """Load Excel file without headers (raw data)."""
    print(f"\n📂 Loading Excel file...")
    
    try:
        # Read without headers to preserve all rows
        df = pd.read_excel(file_path, header=None)
        print(f"✓ Loaded successfully. Shape: {df.shape} (rows × columns)")
        return df
    except Exception as e:
        raise Exception(f"❌ Error reading Excel file: {str(e)}")


def remove_shilpi_headers(df, num_rows=2):
    """
    STEP 1: Remove first 2 rows (Shilpi report headers).
    These are system-generated header rows that need to be removed.
    """
    print(f"\n🗑️  Step 1: Removing first {num_rows} Shilpi header rows...")
    df_cleaned = df.iloc[num_rows:].reset_index(drop=True)
    print(f"✓ Shape after removal: {df_cleaned.shape}")
    return df_cleaned


def filter_column1(df):
    """
    STEP 2: Remove rows where Column1 is null, blank, or contains '**'.
    This is equivalent to applying filter in Power Query on Column 1.
    """
    print(f"\n🔍 Step 2: Filtering Column 1 (removing null/blank/**)...")
    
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
    
    removed_rows = initial_rows - len(df_filtered)
    print(f"✓ Removed {removed_rows} rows")
    print(f"✓ Remaining rows: {len(df_filtered)}")
    
    return df_filtered


def transpose_data(df, step_name=""):
    """Transpose the DataFrame."""
    print(f"\n🔄 {step_name}: Transposing data...")
    df_transposed = df.T.reset_index(drop=True)
    print(f"✓ New shape: {df_transposed.shape}")
    return df_transposed


def merge_columns(df):
    """
    STEP 4: Merge Column1 and Column2 with space separator.
    This combines the two header rows into one.
    """
    print(f"\n🔗 Step 4: Merging Column 1 and Column 2 with space separator...")
    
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
    
    print(f"✓ Merged successfully")
    return df_result


def clean_and_trim_column(df, column_name='Merged'):
    """
    STEP 5: Clean and Trim the merged column.
    Clean: Removes extra spaces, line breaks, non-printable characters
    Trim: Removes leading/trailing spaces
    """
    print(f"\n🧹 Step 5: Cleaning and trimming '{column_name}' column...")
    
    df_cleaned = df.copy()
    
    # Clean: Remove extra spaces, line breaks, etc.
    df_cleaned[column_name] = df_cleaned[column_name].str.replace(r'\s+', ' ', regex=True)
    
    # Trim: Remove leading/trailing spaces
    df_cleaned[column_name] = df_cleaned[column_name].str.strip()
    
    print(f"✓ Cleaned and trimmed successfully")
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
    print(f"\n🔄 Step 8: Unpivoting value columns (NSE-Turnover Jobbing to ALL Brokerage)...")
    
    # Get column names
    columns = list(df.columns)
    print(f"  Total columns: {len(columns)}")
    print(f"  All columns before unpivot: {columns}")
    
    # Find the Month Year column
    month_year_idx = None
    for idx, col in enumerate(columns):
        if 'month' in col.lower() and 'year' in col.lower():
            month_year_idx = idx
            print(f"  Found 'Month Year' column at index {idx}: '{col}'")
            break
    
    if month_year_idx is None:
        print(f"⚠️  Warning: Could not find 'Month Year' column. Using first 3 columns as ID.")
        month_year_idx = 2  # Fallback
    
    # ID columns: Everything up to and including Month Year
    id_cols = columns[:month_year_idx + 1]
    
    # Columns to unpivot: Everything after Month Year
    value_cols = columns[month_year_idx + 1:]
    
    print(f"\n  ID columns (keeping): {id_cols}")
    print(f"  Value columns to unpivot ({len(value_cols)}): {value_cols}")
    print(f"  Each row will be repeated {len(value_cols)} times")
    
    if len(value_cols) == 0:
        print(f"⚠️  Warning: No columns to unpivot!")
        return df
    
    # Show sample data before unpivot
    print(f"\n  Sample data BEFORE unpivot:")
    print(df[id_cols + value_cols[:3]].head(2).to_string())
    
    # Perform unpivot (melt in pandas)
    df_unpivoted = pd.melt(
        df,
        id_vars=id_cols,
        value_vars=value_cols,
        var_name='Attribute',
        value_name='Value'
    )
    
    # Sort by ID columns to group all rows of same client together
    # This ensures Client Name appears multiple times consecutively
    print(f"\n  Sorting data to group clients together...")
    df_unpivoted = df_unpivoted.sort_values(by=id_cols).reset_index(drop=True)
    
    print(f"\n✓ Unpivoted successfully")
    print(f"✓ New shape: {df_unpivoted.shape}")
    print(f"✓ New columns: {list(df_unpivoted.columns)}")
    print(f"\n✓ Sample data AFTER unpivot (first 10 rows to show client grouping):")
    print(df_unpivoted.head(10).to_string())
    
    return df_unpivoted


def filter_totals(df):
    """
    STEP 9: Filter out rows containing 'Total' or 'All' in the Attribute column.
    This removes summary rows that would cause double-counting.
    """
    print(f"\n🔍 Step 9: Filtering out 'Total' and 'All' from Attribute column...")
    
    # Get column names
    columns = list(df.columns)
    
    # Find the Attribute column
    if 'Attribute' in df.columns:
        filter_column = 'Attribute'
    else:
        # Fallback to the column before Value
        filter_column = columns[-2]
    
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
    print(f"\n📋 Step 10: Duplicating 'Month Year' column...")
    
    columns = list(df.columns)
    print(f"  Current columns: {columns}")
    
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
    
    print(f"  Found Month Year column: '{month_year_col}' at position {month_year_idx}")
    print(f"  Sample values: {df[month_year_col].head(3).tolist()}")
    
    # Create a copy
    df_copy = df.copy()
    
    # Insert the duplicate right after the Month Year column
    insert_position = month_year_idx + 1
    df_copy.insert(insert_position, f"{month_year_col} - Copy", df_copy[month_year_col].copy())
    
    print(f"✓ Column duplicated successfully")
    print(f"✓ New column: '{month_year_col} - Copy' inserted at position {insert_position}")
    print(f"✓ New column order: {list(df_copy.columns)}")
    
    return df_copy


def transform_to_month_name(df):
    """
    STEP 11: Transform original Month Year column to show month name.
    Right click -> Transform -> Month -> Name of Month
    Converts date to month name (e.g., 'January', 'February', 'September', etc.)
    """
    print(f"\n📅 Step 11: Transforming 'Month Year' to month name...")
    
    columns = list(df.columns)
    
    # Find the Month Year column (not the Copy)
    month_year_col = None
    for col in columns:
        if 'month' in col.lower() and 'year' in col.lower() and 'copy' not in col.lower():
            month_year_col = col
            break
    
    if month_year_col is None:
        print(f"⚠️  Could not find Month Year column")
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
        
        print(f"✓ Converted to month names")
        print(f"  Sample values after: {df[month_year_col].head(3).tolist()}")
    except Exception as e:
        print(f"⚠️  Could not convert to month names: {e}")
        print(f"  Keeping original values")
    
    return df


def transform_to_year(df):
    """
    STEP 12: Transform 'Month Year - Copy' column to show year as TEXT.
    Right click -> Transform -> Year -> Year
    Then change data type to TEXT.
    Extracts year from date and converts to text format.
    """
    print(f"\n📅 Step 12: Transforming 'Month Year - Copy' to year (TEXT)...")
    
    columns = list(df.columns)
    
    # Find the Month Year - Copy column
    month_year_copy_col = None
    for col in columns:
        if 'month' in col.lower() and 'year' in col.lower() and 'copy' in col.lower():
            month_year_copy_col = col
            break
    
    if month_year_copy_col is None:
        print(f"⚠️  Could not find Month Year - Copy column")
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
        
        print(f"✓ Converted to year (TEXT format)")
        print(f"  Sample values after: {df[month_year_copy_col].head(3).tolist()}")
    except Exception as e:
        print(f"⚠️  Could not convert to year: {e}")
        print(f"  Keeping original values")
    
    return df


def add_month_custom_column(df):
    """
    STEP 13: Add custom column 'month' with formula:
    Text.Start([Month Year], 3) & "'" & Text.End([Month Year - Copy], 2)
    
    This creates a short format like "Jan'24" or "Sep'25"
    """
    print(f"\n➕ Step 13: Adding custom 'month' column...")
    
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
        print(f"⚠️  Could not find Month Year columns")
        print(f"  Available columns: {columns}")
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
    
    print(f"✓ Custom column 'month' added successfully")
    print(f"  Sample values: {df['month'].head(5).tolist()}")
    
    return df


def reorganize_columns(df):
    """
    STEP 14: Remove Month Year and Month Year - Copy columns.
    Move the 'month' column to 3rd position (after Client Name).
    """
    print(f"\n🔄 Step 14: Reorganizing columns...")
    
    columns = list(df.columns)
    print(f"  Columns before: {columns}")
    
    # Find columns to remove
    cols_to_remove = []
    for col in columns:
        if 'month' in col.lower() and 'year' in col.lower():
            cols_to_remove.append(col)
    
    print(f"  Removing columns: {cols_to_remove}")
    
    # Remove Month Year and Month Year - Copy columns
    df_cleaned = df.drop(columns=cols_to_remove)
    
    # Get remaining columns
    remaining_cols = list(df_cleaned.columns)
    print(f"  Columns after removal: {remaining_cols}")
    
    # Move 'month' column to position 2 (3rd position, after Client Code and Client Name)
    if 'month' in remaining_cols:
        # Remove 'month' from its current position
        remaining_cols.remove('month')
        
        # Insert 'month' at position 2 (3rd position: 0=Client Code, 1=Client Name, 2=month)
        remaining_cols.insert(2, 'month')
        
        # Reorder dataframe
        df_cleaned = df_cleaned[remaining_cols]
        
        print(f"✓ Moved 'month' column to position 3 (after Client Name)")
    
    print(f"✓ Final columns: {list(df_cleaned.columns)}")
    print(f"✓ Final shape: {df_cleaned.shape}")
    
    return df_cleaned


def save_output(df, output_folder, original_filename):
    """Save the cleaned DataFrame to Excel with Power Query styling."""
    print(f"\n💾 Saving output...")
    
    # Create output folder if it doesn't exist
    os.makedirs(output_folder, exist_ok=True)
    
    # Generate output filename
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    base_name = os.path.splitext(os.path.basename(original_filename))[0]
    output_filename = f"{base_name}_cleaned_{timestamp}.xlsx"
    output_path = os.path.join(output_folder, output_filename)
    
    # Save to Excel with formatting (Power Query "Close & Load" style)
    print(f"  Applying Power Query style formatting...")
    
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
    
    print(f"✓ Applied formatting: Header colors, alternating rows, filters, frozen panes")
    print(f"✓ File saved: {output_filename}")
    print(f"✓ Location: {output_path}")
    print(f"✓ Rows: {df.shape[0]}, Columns: {df.shape[1]}")
    
    return output_path


def run_etl():
    """
    Main ETL pipeline - Part 1: Data Cleaning
    
    STEPS:
    1. Remove first 2 rows (Shilpi headers)
    2. Filter Column 1 (remove null/blank/**)
    3. Transpose
    4. Merge Column1 and Column2 with space
    5. Clean and Trim
    6. Transpose back
    7. Use first row as headers
    8. Unpivot columns after Month Year
    9. Filter out 'Total' and 'All' from Attribute column
    10. Duplicate Month Year column
    11. Transform Month Year to month name
    12. Transform Month Year Copy to year (TEXT)
    13. Add custom 'month' column (e.g., "Jan'24")
    14. Remove Month Year columns and move 'month' to position 3
    """
    print("=" * 60)
    print("🚀 PART 1: BROKERAGE DATA CLEANING")
    print("=" * 60)
    
    try:
        # Find latest file
        input_file = find_latest_file(SOURCE_FOLDER)
        
        # Load Excel file
        df = load_excel_file(input_file)
        
        print("\n" + "=" * 60)
        print("📋 HEADER PREPARATION")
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
        
        print("\n" + "=" * 60)
        print("📋 DATA TRANSFORMATION")
        print("=" * 60)
        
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
        
        print("\n" + "=" * 60)
        print("✅ PART 1 COMPLETED SUCCESSFULLY!")
        print("=" * 60)
        print(f"📥 Input:  {os.path.basename(input_file)}")
        print(f"📤 Output: {os.path.basename(output_file)}")
        print("=" * 60)
        
        return output_file
        
    except Exception as e:
        print("\n" + "=" * 60)
        print(f"❌ PART 1 FAILED")
        print("=" * 60)
        print(f"Error: {str(e)}")
        print("=" * 60)
        raise


if __name__ == "__main__":
    try:
        output_file = run_etl()
        print(f"\n✓ You can find your cleaned file at:")
        print(f"  {output_file}")
    except Exception as e:
        print(f"\n✗ Process failed. Please check the error above.")
        exit(1)
