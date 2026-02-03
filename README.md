# Executive Hours Excel Template

This repository contains a VBA macro that builds an Excel template for tracking hours, mileage, and totals. The macro creates three sheets:

- **Invoice**: Client-facing totals that reference the Summary sheet.
- **Hours**: Enter daily hours and mileage.
- **Summary**: Automatically calculates totals and reimbursement based on your inputs.

## How to use in Excel

1. Open a new Excel workbook.
2. Press `Alt + F11` to open the VBA editor.
3. Insert a new module (`Insert` → `Module`).
4. Copy the contents of `template_generator.bas` into the module.
5. Run `BuildExecutiveHoursTemplate`.

After the macro runs, fill in your hours on the **Hours** sheet and adjust the hourly and mileage rates on the **Summary** sheet as needed.
