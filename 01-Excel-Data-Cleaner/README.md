# Excel Data Cleaner

**Purpose:** One-click cleaning and standardization of messy data while preserving the original worksheet formatting.

## Highlights
- Copies `RawData` → creates `CleanData` with **100% formatting preserved** (column widths, borders, colors, shapes).
- Header on **row 2** by default (configurable).
- Normalizes columns:
  - `CustomerName` → Proper Case
  - `Phone` → digits only
  - `Amount` → two decimals
  - `Date` → `YYYY-MM-DD` (stored as real dates)
- Removes duplicates by `CustomerName + Phone + Amount + Date`.
- Friendly fallbacks if `RemoveDuplicates` is not available (dictionary-based de-dup).

## Files
- `src/Cleaner.bas` – main cleaning logic (format-preserving).
- `src/RegexHelper.bas` – helpers: `TrimAll`, `ExtractDigits`.
- `src/DemoSetup.bas` – macros to show the cleaner form, generate English test data, and create an Instructions sheet.
- `sample/RawData-sample.xlsx` – sample dataset with header on row 2.

## Setup
1. Open the VBA Editor (`ALT + F11`).
2. Import `src/RegexHelper.bas`, `src/Cleaner.bas`, `src/DemoSetup.bas`.
3. Create a simple UserForm named `frmCleaner`:
   - Add a `CommandButton` (`Name = btnClean`, `Caption = "Start Cleaning"`)
   - Add a `Label` (`Name = LabelStatus`, `Caption = "Status: Waiting"`)
   - In the button click, call: `RunDataCleaning_PreserveFormat 2`
4. Run `GenerateTestData_English` to create sample `RawData`.
5. Run `GenerateInstructionsSheet` to add an English “Instructions” page and a **Start Data Cleaning** button.
6. Click the button and review the results in `CleanData`.

## Tested On
- Windows 11 + Excel 365 (English locale)

## Notes
- If your header is **not** on row 2, call `RunDataCleaning_PreserveFormat <YourHeaderRow>`.
- If there are merged cells inside the data range, `RemoveDuplicates` may fail. The module will automatically fall back to a safe, dictionary-based de-duplication.
