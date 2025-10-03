Attribute VB_Name = "modTable"
Public Sub table()

Sheets("Extracted Data").Select
    Range("A1").CurrentRegion.Select
    ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1").CurrentRegion, , xlYes).Name = _
        "Table2"
    Range("Table2[#All]").Select
    
End Sub
