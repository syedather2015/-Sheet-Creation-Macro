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
