# Excel Formatter Studio

A lightweight Windows desktop application (Python + Tkinter + `openpyxl`) that formats raw service report Excel workbooks (`.xlsx`) into multi-sheet filtered reports **without modifying any original data values**.

## Features

- **Service Report Preset (`IO` / `WO` / `PM`):**
  - Splits and filters records into `IO`, `WO`, and `PM` sheets with dynamic AutoFilters.
  - Adds quick-access summary columns (`SFA`, `Other Comment`, `Contact No 1`, `Contact No 2`, `City`, `Service Number`) with yellow header highlights.
  - Consistent formatting across **all** sheets (`IO`, `WO`, `PM`):
    - **Center & Middle alignment** on headers and data cells
    - **Wrap Text** enabled
    - **Row Height = `30`**
    - **All thin borders**
    - **Same hidden columns** on `IO`, `WO`, and `PM` (including `Sub Status`, `User Inserted`, `Complaint`, `Assign Technician`, `Collection/Delivery Status`, `Customer Preferred Date`, `Customer Preferred Time`, `Part Requisition Status`, `Part Requisition Number`, etc.)
- **Custom Template Mode:**
  - Pick any formatted `.xlsx` file as a reference template to inspect its sheets, columns, hidden columns, freeze panes, and filters, and apply that exact layout to new raw Excel files.
- **Custom Output Name & Folder:**
  - Rename the output `.xlsx` file and choose the destination folder directly from the UI.
- **Standalone `.exe` Builder:**
  - Run `Build_EXE.bat` to package the app into `dist\ExcelFormatterStudio.exe` using PyInstaller.

## How to Run

1. Install Python 3.10+ (with `tkinter`, included on Windows).
2. Double-click `Run_Excel_Formatter.bat` (auto-installs `openpyxl` if missing).
3. Select your input `.xlsx` file, set the output name/folder, and click **Format Excel**.

## Build Standalone EXE

Double-click `Build_EXE.bat` to generate `dist\ExcelFormatterStudio.exe`.
