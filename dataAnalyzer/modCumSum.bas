Attribute VB_Name = "modCumSum"
Public Sub cummulativeSum()

Dim y As Long
Dim lastCellC As String


lastCellC = ActiveSheet.Cells(Rows.Count, "C").End(xlUp).row

Range("D2").Select
ActiveCell.FormulaR1C1 = "=RC[-1]"

For y = 3 To lastCellC
    
    Range("D" & y).Select
    ActiveCell.FormulaR1C1 = "=R[-1]C+RC[-1]"
    
Next y
    
End Sub
