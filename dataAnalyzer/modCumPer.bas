Attribute VB_Name = "modCumPer"

Public Sub cummulativePer()

    Dim z As Long
    Dim lastPercent As Integer
    Dim j As Integer
        
    lastPercent = ActiveSheet.Cells(Rows.Count, "D").End(xlUp).row

    Columns("E:E").Select
    Selection.NumberFormat = "0%"
    
        
    For z = 2 To lastPercent
    
    Range("E" & z).Select
    ActiveCell.Formula = Cells(z, "D") / Cells(lastPercent, "D")
        
             
    Next z
    
    Columns("D:D").Select
    Selection.EntireColumn.Hidden = True
    Columns("A:A").Select
    Columns("A:A").Delete

End Sub


