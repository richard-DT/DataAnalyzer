Attribute VB_Name = "modNumbering"
Public Sub numbering()
Dim q As Long
Dim qCell As String

    Columns("A:A").Select
    Selection.Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    Range("A1").Select
    ActiveCell.FormulaR1C1 = "No."
    Range("A1").Select
    With Selection.Font
        .Name = "Calibri"
        .Size = 14
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleNone
        .ThemeColor = xlThemeColorLight1
        .TintAndShade = 0
        .ThemeFont = xlThemeFontMinor
    End With
    Selection.Font.Bold = True


qCell = ActiveSheet.Cells(Rows.Count, "B").End(xlUp).row

For q = 2 To qCell
    
    Cells(q, "A") = q - 1
    
Next q

    Columns("A").EntireColumn.AutoFit

End Sub
