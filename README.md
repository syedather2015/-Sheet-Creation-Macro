## Macro Code

You can copy the entire macro code below and paste it into a new VBA module in your workbook:

```vba
Sub SHEET_CREATION()
    Sheets("Sheet1").Name = "REVIEW DATA"
    Sheets.Add After:=Sheets("REVIEW DATA")
    ActiveSheet.Name = "ORIGINAL DATA"
    Sheets.Add After:=Sheets("ORIGINAL DATA")
    ActiveSheet.Name = "RAW DATA AND GFI"
    Sheets.Add After:=Sheets("RAW DATA AND GFI")
    ActiveSheet.Name = "RETAILER INFORMATION"
    Range("K23").Select
End Sub
```
# Excel VBA Macros Collection

## Sheet Creation Macro

This macro creates and arranges sheets in your workbook with the following steps:

- Rename the existing sheet named **Sheet1** to **REVIEW DATA**  
- Add a new sheet named **ORIGINAL DATA** after **REVIEW DATA**  
- Add a new sheet named **RAW DATA AND GFI** after **ORIGINAL DATA**  
- Add a new sheet named **RETAILER INFORMATION** after **RAW DATA AND GFI**  
- Select cell **K23** on the active sheet  

---
