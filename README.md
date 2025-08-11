# -Sheet-Creation-Macro
Simple Macro to create multiple sheets reducing manual effort and typos and always follow the order of creation of sheeting as defined.

# Excel VBA Macros

This macro performs the following actions in order:

1. Renames the existing sheet named "Sheet1" to "REVIEW DATA".
2. Adds a new sheet named "ORIGINAL DATA" after "REVIEW DATA".
3. Adds a new sheet named "RAW DATA AND GFI" after "ORIGINAL DATA".
4. Adds a new sheet named "RETAILER INFORMATION" after "RAW DATA AND GFI".
5. Selects cell K23 on the active sheet.

### How to use

1. Open your Excel workbook.
2. Press `Alt + F11` to open the VBA editor.
3. Import this macro file (`SheetCreation.bas`) or paste the code into a new module.
4. Run the macro named `SHEET_CREATION` to create and arrange the sheets.
