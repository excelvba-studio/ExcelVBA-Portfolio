# ExcelVBA-Portfolio

A curated portfolio of Excel VBA mini-products ready for business use and client demos.

## Projects

1. **Excel Data Cleaner** (`01-Excel-Data-Cleaner/`)
   - One-click cleaning and standardization of raw data.
   - Preserves the original sheet formatting by copying `RawData` to `CleanData` first.
   - Normalizes **CustomerName**, **Phone**, **Amount**, **Date**, and removes duplicates.

## How to import .bas files into Excel
1. Open your workbook → `ALT + F11` to open the VBA editor.
2. `File → Import File…` and select the needed `.bas` files under each project's `src/` folder.
3. Save as a macro-enabled workbook (`.xlsm`).

## Requirements
- Windows 11 + Excel 365 (recommended)
- Trust access to the VBA Object Model (Excel Options → Trust Center)
