VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "Wipes Data Analyzerr 3.2"
   ClientHeight    =   4275
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   9588.001
   OleObjectBlob   =   "UserForm1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'1. 15Jul2021 rev 1 update: rejection of wrong inputs at the combo boxes
'2. 17Jul2021 rev 2 update: inclusion of pareto data options
'3. 17Jul2021 rev 2.1 update: extracted data formatting
'4. 17Jul2021 rev 3 update: inclusion of delays by category
'5. 22Jul2021 rev 3.1 update: CInt, CString, closing remarks, userform1.show on opening, click me button
'6. 4Sep2021 rev 3.2 update: display all entries in summary sheet(disable time delay filtering)
'                           : Include shift selection


Private Sub UserForm_Initialize()

Call ReportDate

End Sub
Private Sub ComboBox1_Change()

ComboBox3.Value = ""

    If ComboBox1.Value = "September" Then
            ComboBox3.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30)
        ElseIf ComboBox1.Value = "April" Then
            ComboBox3.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30)
        ElseIf ComboBox1.Value = "June" Then
            ComboBox3.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30)
        ElseIf ComboBox1.Value = "November" Then
            ComboBox3.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30)
        ElseIf ComboBox1.Value = "February" Then
            ComboBox3.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28)
        Else
            ComboBox3.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31)
    End If
    
ComboBox5.Value = ""
ComboBox5.List = Array("Day", "Night")
     
End Sub
Private Sub ComboBox2_Change()

ComboBox4.Value = ""

    If ComboBox2.Value = "September" Then
            ComboBox4.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30)
        ElseIf ComboBox2.Value = "April" Then
            ComboBox4.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30)
        ElseIf ComboBox2.Value = "June" Then
            ComboBox4.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30)
        ElseIf ComboBox2.Value = "November" Then
            ComboBox4.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30)
        ElseIf ComboBox2.Value = "February" Then
            ComboBox4.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28)
        Else
            ComboBox4.List = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31)
    End If

ComboBox6.Value = ""
ComboBox6.List = Array("Day", "Night")

End Sub

Public Sub CommandButton1_Click()

Dim WBx As Workbook 'E-Process Log
Dim WBy As Workbook 'BCC Weekly Report

'Test Data
Dim k As Long
k = Year(Now)

    If k - 2020 > 3 Then
        MsgBox "Program Expired,,, pls contact the program developer for critical updates!!"
        ThisWorkbook.Close
        Exit Sub
        End If

    If ComboBox1.Value = "" Then
        MsgBox "Starting Month has no data"
        Exit Sub
    End If

    If ComboBox2.Value = "" Then
        MsgBox "Ending Month has no data"
        Exit Sub
    End If
    If ComboBox3.Value = "" Then
        MsgBox "Starting Day has no data"
        Exit Sub
    'ElseIf ComboBox3.Value > 31 Then
    '    MsgBox "Wrong Day Selected"
    '    Exit Sub
    End If

    If ComboBox4.Value = "" Then
        MsgBox "Ending day has no data"
        Exit Sub
    'ElseIf ComboBox4.Value > 31 Then
    '    MsgBox "Wrong Day Selected"
    '    Exit Sub
    End If
    
    'If ComboBox1.Value = ComboBox2.Value And ComboBox3.Value > ComboBox4.Value Then
    '    MsgBox "Pls check your date"
    '    Exit Sub
    'End If
    
Dim C3, C4, Shift5, Shift6 As Integer
Dim C1, C2, Shift1, Shift2 As String
C3 = CInt(ComboBox3.Value)
C4 = CInt(ComboBox4.Value)
C1 = CStr(ComboBox1.Value)
C2 = CStr(ComboBox2.Value)
Shift1 = CStr(ComboBox5.Value)
Shift2 = CStr(ComboBox6.Value)

    If C3 > 31 Or C3 < 1 Then
        MsgBox "Wrong Start Day Selected"
        Exit Sub
    End If

    If C4 > 31 Or C4 < 1 Then
        MsgBox "Wrong End Day Selected"
        Exit Sub
    End If
    
    If C1 = C2 And C3 > C4 Then
        MsgBox "End date is earlier than Start date"
        Exit Sub
    End If
    
    If Shift1 = "Night" Then
        Shift5 = 1
        Else: Shift5 = 0
    End If
    
    If Shift2 = "Day" Then
        Shift6 = 0
        Else: Shift6 = 1
    End If


'1. Create new workbook

Set WBy = Workbooks.Add()

'2. rename and add worksheets

Call AddWs

'3. format sheets

Call FormatWs



'4. Open E-Process Log

MsgBox "open E-Process Log"
Dim eProcessLog As Variant
eProcessLog = Application.GetOpenFilename()

'if cancel button is pressed
If eProcessLog = False Then
    WBy.Close SaveChanges:=False
    Exit Sub
Else
    Set WBx = Workbooks.Open(eProcessLog)
    Application.EnableEvents = False
End If

'If wrong excel file is opened

If Sheets(1).Name <> "Data" Then
    MsgBox "Sorry,, you selected a wrong file"
    WBy.Close SaveChanges:=False
    WBx.Close SaveChanges:=False
    
    Exit Sub
Else
Sheets("Data").Activate
End If


If Range("a1") <> "Item No.3.0" Then
    MsgBox "Sorry,, you selected a wrong version of E-process log"
    WBy.Close SaveChanges:=False
    WBx.Close SaveChanges:=False
    Exit Sub
'Else
    'Set WBx = Workbooks.Open(eProcessLog)
    'Application.EnableEvents = False
End If


'5. Copy data from E-process log

Dim i, dayStart, dayStart2, dayEnd, dayEnd2, firstSheet, lastSheet As Integer
Dim lastRow As String


'Start of copying eprocess log (same month)
If C1 = C2 Then
    
    dayStart = C3
    dayEnd = C4
    firstSheet = dayStart * 2 + Shift5
    lastSheet = (dayEnd * 2) + Shift6
    
    
    For i = firstSheet To lastSheet
    
        'Application.ScreenUpdating = False
        WBx.Activate
        Sheets(i).Select
        Range("E3:M62").Select
        Selection.Copy
        WBy.Activate
        lastRow = ActiveSheet.Cells(Rows.Count, "A").End(xlUp).row + 1
        Range("A" & lastRow).Select
        Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
            :=False, Transpose:=False
    
    Next i
    
    WBx.Activate
    Application.DisplayAlerts = False
    WBx.Close
' End of copying eprocess log (same month)


'Start of copying eprocess log (different month)

Else
    
    dayStart = C3
    dayEnd = 31
    firstSheet = dayStart * 2 + Shift5
    lastSheet = (dayEnd * 2) + 1
    
    For i = firstSheet To lastSheet
    
        'Application.ScreenUpdating = False
        WBx.Activate
        Sheets(i).Select
        Range("E3:M62").Select
        Selection.Copy
        WBy.Activate
        lastRow = ActiveSheet.Cells(Rows.Count, "A").End(xlUp).row + 1
        Range("A" & lastRow).Select
        Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
            :=False, Transpose:=False
    
    Next i
        
    WBx.Activate
    Application.DisplayAlerts = False
    WBx.Close
    
MsgBox "Pls open the 2nd E-Process Log"
eProcessLog = Application.GetOpenFilename()
If eProcessLog = False Then
    WBy.Close SaveChanges:=False
    Exit Sub
Else
    Set WBx = Workbooks.Open(eProcessLog)
    Application.EnableEvents = False
    
End If

    dayStart2 = 1
    dayEnd2 = C4
    firstSheet = dayStart2 * 2
    lastSheet = (dayEnd2 * 2) + Shift6
    
    For i = firstSheet To lastSheet
    
        'Application.ScreenUpdating = False
        WBx.Activate
        Sheets(i).Select
        Range("E3:M62").Select
        Selection.Copy
        WBy.Activate
        lastRow = ActiveSheet.Cells(Rows.Count, "A").End(xlUp).row + 1
        Range("A" & lastRow).Select
        Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
            :=False, Transpose:=False
    
    Next i
    
WBx.Activate
Application.DisplayAlerts = False
WBx.Close
    
' End of copying eprocess log (different month)
End If
    
    WBy.Activate
    Range("A:I").Select
    Columns("A:I").EntireColumn.AutoFit

    

    
'6. Data Filtering

    Rows("1:1").Select
    Selection.AutoFilter
    Rows("2:2").Select
    ActiveWindow.FreezePanes = True

With ActiveSheet.Range("A1").CurrentRegion
        .AutoFilter Field:=8, Criteria1:="="
        '.AutoFilter Field:=7, Criteria1:="="
        '.AutoFilter Field:=6, Criteria1:="="
        '.AutoFilter Field:=5, Criteria1:="="
        '.AutoFilter Field:=3, Criteria1:="="
End With
    
    ActiveSheet.Range("a2:i10000").SpecialCells(xlCellTypeVisible).Rows.Delete
    Application.DisplayAlerts = True
    ActiveSheet.AutoFilterMode = False
    Columns("D:D").Select
    Selection.Cut
    Columns("J:J").Select
    Selection.Insert Shift:=xlToRight
    
'7. Classification of Data

    Rows("1:1").Select
    Selection.AutoFilter
    ActiveSheet.Range("A1").CurrentRegion.AutoFilter Field:=5, Criteria1:="<>"
    Cells.Select
    Selection.Copy
    ActiveSheet.AutoFilterMode = False
    Sheets("Classification").Select
    Cells.Select
    ActiveSheet.Paste
    Columns("A:I").Select
    Columns("A:I").EntireColumn.AutoFit
    Columns("F:G").Select
    Selection.Delete Shift:=xlToLeft
    Rows("2:2").Select
    ActiveWindow.FreezePanes = True
    
    
    
' checking of Delay(mins) Data

Dim chkTime As String, chk As Long
chkTime = ActiveSheet.Cells(Rows.Count, "G").End(xlUp).row

For chk = 2 To chkTime
    
    If IsNumeric(Range("G" & chk).Value) = False Then
        MsgBox "Wrong 'Time Taken' entry on any of the worksheets, pls double check"
        WBy.Close SaveChanges:=False
        Exit Sub
    End If
    
Next chk


'8. By Delay Data Tabulation

    Call DelayDataTabulations
    
    Sheets("By Delay").Activate
    [A1:E1] = Split("ItemNo Delay_General Delay(mins) Cum_Sum Percentage")
    
    Range("A1:E1").Select
    
    With Selection.Font
        .Name = "Calibri"
        .Bold = True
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
    Columns("A:E").EntireColumn.AutoFit
    Rows("2:2").Select
    ActiveWindow.FreezePanes = True
    Range("B1:C1").Select
    Selection.AutoFilter
    ActiveWorkbook.Worksheets("By Delay").AutoFilter.Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("By Delay").AutoFilter.Sort.SortFields.Add2 key:= _
        Range("C1"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:= _
        xlSortNormal
    With ActiveWorkbook.Worksheets("By Delay").AutoFilter.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    ActiveSheet.AutoFilterMode = False
    
' Pareto Options (Full or Top 25)
    
    If OptionButton2 = True Then
    
        Rows("27:300").Select
        Selection.Delete Shift:=xlUp
    
    End If
    
    Call cummulativeSum
    Call cummulativePer
    Call Pareto
    Call numbering
    
'9. By Stops Data Tabulation

    Call freqDataTabulations
    
    Sheets("By Stops").Activate
    [A1:E1] = Split("ItemNo Delay_General Freq Cum_Sum Percentage")
    
    Range("A1:E1").Select
    
    With Selection.Font
        .Name = "Calibri"
        .Bold = True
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
    Columns("A:E").EntireColumn.AutoFit
    Rows("2:2").Select
    ActiveWindow.FreezePanes = True
    Range("B1:C1").Select
    Selection.AutoFilter
    ActiveWorkbook.Worksheets("By Stops").AutoFilter.Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("By Stops").AutoFilter.Sort.SortFields.Add2 key:= _
        Range("C1"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:= _
        xlSortNormal
    With ActiveWorkbook.Worksheets("By Stops").AutoFilter.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    ActiveSheet.AutoFilterMode = False
    
' Pareto Options (Full or Top 25)
    
    If OptionButton2 = True Then
    
        Rows("27:300").Select
        Selection.Delete Shift:=xlUp
    
    End If
    
    
    Call cummulativeSum
    Call cummulativePer
    Call Pareto
    ActiveChart.ChartTitle.Text = "ST07 By Number of Stops Pareto"
    ActiveSheet.Shapes("Chart 1").Left = 400
    Call numbering
    
'10. By Category Data Tabulation

    Call CatDataTabulations
    
    Sheets("By Categories").Activate
    [A1:E1] = Split("ItemNo Category Delay(mins) Cum_Sum Percentage")
    
    Range("A1:E1").Select
    
    With Selection.Font
        .Name = "Calibri"
        .Bold = True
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
    Columns("A:E").EntireColumn.AutoFit
    Rows("2:2").Select
    ActiveWindow.FreezePanes = True
    Range("B1:C1").Select
    Selection.AutoFilter
    ActiveWorkbook.Worksheets("By Categories").AutoFilter.Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("By Categories").AutoFilter.Sort.SortFields.Add2 key:= _
        Range("C1"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:= _
        xlSortNormal
    With ActiveWorkbook.Worksheets("By Categories").AutoFilter.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    ActiveSheet.AutoFilterMode = False
    
' Pareto Options (Full or Top 25)
    
    If OptionButton2 = True Then
    
        Rows("27:300").Select
        Selection.Delete Shift:=xlUp
    
    End If
    
    Call CatConvert
    Call cummulativeSum
    Call cummulativePer
    Call Pareto
    ActiveChart.ChartTitle.Text = "ST07 By Category Pareto"
    ActiveSheet.Shapes("Chart 1").Left = 300
    Call numbering

'11. Tables

    Sheets("Extracted Data").Select
    Range("A1").CurrentRegion.Select
    ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1").CurrentRegion, , xlYes).Name = _
        "Extract"
        
    'formatting

    Columns("E:G").Select
    With Selection
        .HorizontalAlignment = xlGeneral
        .VerticalAlignment = xlBottom
        .WrapText = True
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    
        Columns("A:D").Select
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    
    Columns("H:I").Select
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    
    Columns("E:E").ColumnWidth = 34.71
    Columns("F:F").ColumnWidth = 64
    Columns("G:G").ColumnWidth = 83.57
    Range("A1").Select
    
    Sheets("Classification").Select
    Range("A1").CurrentRegion.Select
    ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1").CurrentRegion, , xlYes).Name = _
        "Classi"
        
    'formatting
    Range("A:D").Select
        With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
        Range("E:G").Select
        With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    Range("A1").Select
    
    Sheets("By Delay").Select
    Range("A1").CurrentRegion.Select
    ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1").CurrentRegion, , xlYes).Name = _
        "Delay"
    Call TableFormat
    Range("A1").Select
    
    Sheets("By Stops").Select
    Range("A1").CurrentRegion.Select
    ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1").CurrentRegion, , xlYes).Name = _
        "Freq"
    Call TableFormat
    Range("A1").Select
    
        Sheets("By Categories").Select
    Range("A1").CurrentRegion.Select
    ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1").CurrentRegion, , xlYes).Name = _
        "Category"
    Call TableFormat
    Range("A1").Select
    
MsgBox "Data Analytics done,,, pls review the data and start improving your machine performance!!!"
Application.DisplayAlerts = False
'Workbooks("bccReportGenerator 3.1").Close
ThisWorkbook.Close

End Sub

'2. add worksheets

Private Sub AddWs()

  Dim Ws As Worksheet
  Set Ws = Worksheets("Sheet1")
  Ws.Name = "Extracted Data"
  
  Sheets.Add(After:=Sheets("Extracted Data")).Name = "Classification"
  Sheets.Add(After:=Sheets("Classification")).Name = "By Delay"
  Sheets.Add(After:=Sheets("By Delay")).Name = "By Stops"
  Sheets.Add(After:=Sheets("By Stops")).Name = "By Categories"
  
End Sub
      
'3. format worksheets

Private Sub FormatWs()

'extracted data sheet
    Worksheets("Extracted Data").Activate
    [A1:I1] = Split("Month Day Time Freq Category Delay_General Delay_Details Action_Taken Delay(mins)")
    
    Range("A1:I1").Select
    
    With Selection.Font
        .Name = "Calibri"
        .Bold = True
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
    'Columns("A:I").EntireColumn.AutoFit
    
End Sub

Private Sub TableFormat()

        Columns("A:E").Select
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    Range("B2:B1048576").Select
    With Selection
        .HorizontalAlignment = xlGeneral
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    
    Range("A1").CurrentRegion.Select
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With


End Sub

