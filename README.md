# Brokerage ETL Pipeline - User Guide

## Overview
This automated ETL (Extract, Transform, Load) pipeline processes Shilpi brokerage reports and generates cleaned, enriched output files. The pipeline consists of 3 parts that run sequentially:
- **Part 1:** Data Cleaning & Transformation
- **Part 2:** Segment Wise Lookup
- **Part 3:** Master Referral Merge

## Prerequisites

### 1. Install Dependencies
Open PowerShell in the Code directory and run:
```powershell
cd "c:\Users\Administrator\Downloads\project\Code"
pip install -r requirements.txt
```

This will install:
- `pandas` - For data processing and Excel operations
- `openpyxl` - For Excel file formatting and styling

### 2. Verify File Paths

Before running the script, ensure the following paths and files exist:

#### Source Files Location:
- **Raw Brokerage Files:** `E:\INFIN\Master Reports\Source files ELT\`
  - The script automatically picks the latest Excel file from this folder
  - Expected filename pattern: `branchwiseturnoverbrokerage.xlsx` (or similar)

- **Segment Wise Master File:** `E:\INFIN\Master Reports\Source files ELT\Backworking\Segment Wise.xlsx`
  - This file contains the segment mapping data
  - Required columns: `In brokerage sheet`, `Segment`, `Exchange`, `EQ/DERV`, `Brok/Turnover`, `Delv/Jobbing`

- **Master Report File:** `E:\INFIN\Master Reports\master report.xlsm`
  - This Excel macro file contains the Master Referral data
  - Required sheet: `Master referal` (note the spelling)
  - Required columns: `Client Code`, `Client Name`, `Ref_Code1`, `Ref_Name1`, `Self`, `Ref_Code1 % share`, `Is ref_code1 RM?`

#### Output Location:
- **Processed Files:** `E:\INFIN\Master Reports\Processed\`
  - The script will create this folder automatically if it doesn't exist
  - All output files are saved here with timestamp (YYYYMMDD)

### 3. Update File Paths (If Different)

If your file paths are different, open `brokerage_etl_powerquery_logic.py` and update these variables at the top:

```python
# File paths configuration
SOURCE_FOLDER = r"E:\INFIN\Master Reports\Source files ELT"
OUTPUT_FOLDER = r"E:\INFIN\Master Reports\Processed"
SEGMENT_WISE_FILE = r"E:\INFIN\Master Reports\Source files ELT\Backworking\Segment Wise.xlsx"
MASTER_REPORT_FILE = r"E:\INFIN\Master Reports\master report.xlsm"
```

## How to Run

### Execute the Pipeline:
```powershell
cd "c:\Users\Administrator\Downloads\project\Code"
python brokerage_etl_powerquery_logic.py
```

### What Happens:
The script will automatically:
1. Find the latest brokerage file in the source folder
2. Execute Part 1 transformations
3. Execute Part 2 with Segment Wise lookup
4. Execute Part 3 with Master Referral merge
5. Generate 3 output files with color-coded console output

## Pipeline Details

### Part 1: Data Cleaning & Transformation (14 Steps)

**Input:** Raw brokerage file (e.g., `branchwiseturnoverbrokerage.xlsx`)

**Transformations:**
1. Remove first 2 Shilpi header rows
2. Filter Column 1 (remove nulls, blanks, and ** markers)
3. Transpose data
4. Merge Column 1 and Column 2 with space separator
5. Clean and trim merged column
6. Transpose data again
7. Promote first row as headers
8. Unpivot value columns (50 columns → rows)
9. Filter out rows containing 'Total' or 'All' in Attribute
10. Duplicate 'Month Year' column
11. Transform 'Month Year' to month name (e.g., Sep-2025 → September)
12. Transform 'Month Year - Copy' to year (e.g., Sep-2025 → 2025)
13. Add custom 'month' column (e.g., Sep'25)
14. Reorganize columns and remove temporary date columns

**Output:** `Part1_Cleaned_YYYYMMDD.xlsx`
- Columns: `Client Code`, `Client Name`, `month`, `Attribute`, `Value`
- ~1,848 rows (44 clients × 42 attributes)

---

### Part 2: Segment Wise Lookup

**Input:** Part 1 cleaned output

**Process:**
1. Load Segment Wise master file
2. Perform LEFT JOIN on `Attribute` column (matches `In brokerage sheet`)
3. Remove duplicate columns (`Attribute`, `In brokerage sheet`)
4. Move `Value` column to the end

**Output:** `Part2_SegmentWise_YYYYMMDD.xlsx`
- Added columns: `Segment`, `Exchange`, `EQ/DERV`, `Brok/Turnover`, `Delv/Jobbing`
- Final columns (9 total): `Client Code`, `Client Name`, `month`, `Segment`, `Exchange`, `EQ/DERV`, `Brok/Turnover`, `Delv/Jobbing`, `Value`
- ~1,848 rows (with ~1,188 matched, ~660 unmatched)

---

### Part 3: Master Referral Merge

**Input:** Part 2 Segment Wise output

**Process:**
1. Load Master Referral table from `master report.xlsm`
2. Perform LEFT OUTER JOIN on `Client Code`
3. Remove `Client Name_master_ref` duplicate column
4. Reorder columns: place 4 referral columns after `month`

**Output:** `Part3_MasterReferral_YYYYMMDD.xlsx`
- Added columns: `Ref_Code1`, `Ref_Name1`, `Self`, `Ref_Code1 % share`, `Is ref_code1 RM?`
- Final column order (14 total):
  - **A-C:** `Client Code`, `Client Name`, `month`
  - **D-G:** `Ref_Code1`, `Ref_Name1`, `Self`, `Ref_Code1 % share` (Referral columns)
  - **H-L:** `Segment`, `Exchange`, `EQ/DERV`, `Brok/Turnover`, `Delv/Jobbing` (Segment columns)
  - **M:** `Value`
  - **N:** `Is ref_code1 RM?`
- ~1,848 rows

## Output Files

All output files are saved in `E:\INFIN\Master Reports\Processed\` with:
- **Filename format:** `PartX_Description_YYYYMMDD.xlsx` (where YYYYMMDD is current date)
- **Excel formatting:**
  - Blue headers (#4472C4) with white bold text
  - Alternating row colors (white and light blue #D9E2F3)
  - Auto-filtered columns
  - Frozen header row
  - Auto-sized columns

## Console Output

The script provides color-coded console output for easy monitoring:
- 🔵 **Cyan:** Informational messages
- 🟢 **Green:** Success messages and completion status
- 🟡 **Yellow:** Warnings
- 🔴 **Red:** Errors and failures
- 🟣 **Magenta:** File paths
- ⚪ **Bold White:** Statistics and counts

## Troubleshooting

### Common Issues:

1. **"File not found" error:**
   - Verify all file paths in the configuration section
   - Ensure folder structure exists: `E:\INFIN\Master Reports\`

2. **"Worksheet not found" error:**
   - Check that `master report.xlsm` contains sheet named `Master referal`
   - The script checks multiple name variations automatically

3. **"No Excel files found" error:**
   - Ensure at least one Excel file exists in `E:\INFIN\Master Reports\Source files ELT\`
   - Verify the file has `.xlsx` or `.xlsm` extension

4. **Import errors:**
   - Run `pip install -r requirements.txt` again
   - Ensure you're using Python 3.8 or higher

5. **Merge issues (low match rate):**
   - Verify `Segment Wise.xlsx` has matching values in `In brokerage sheet` column
   - Check that `master report.xlsm` has matching Client Codes

## Additional Notes

- The script automatically creates the output folder if it doesn't exist
- Each run generates new files with the current date timestamp
- Previous output files are not overwritten or deleted
- The pipeline stops if any part fails, showing detailed error messages
- All transformations replicate the exact Power Query logic from the original Excel workflow

## Support

For issues or questions, check:
1. Console output for detailed error messages
2. Verify all file paths and folder permissions
3. Ensure source files have the expected structure and column names
