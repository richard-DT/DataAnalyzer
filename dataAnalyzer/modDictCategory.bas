Attribute VB_Name = "modDictCategory"
Option Explicit
Enum ReadCatColumns
    
    rcCategory = 4
    rcDelay_General = 5
    rcDelay_mins
    rcFreq
    
    
End Enum

Enum WriteCatColumns

    wcItemNo = 1
    wcCategory
    wcDelay_mins
    wcFreq
    
End Enum

Enum WriteCatRow

    wrCatHeader = 1
    wrCatStartRow
    
End Enum
    
    

Public Sub CatDataTabulations()
    
    Dim dictC As Dictionary
    
    ' Read Delay Data
    Set dictC = ReadCatData
    
    Debug.Assert Not (dictC Is Nothing)
    Debug.Assert dictC.Count > 0
    
    ' Write Delay Data
    Call WriteCatData(dictC)
    
End Sub

    ' Read Data by Delay
Private Function ReadCatData() As Dictionary
    
    Dim dictC As New Dictionary
    Dim rc As Range
    Set rc = Sheets("Classification").Range("a1").CurrentRegion
    
    Dim Category As String
    Dim Delay_mins As Long
        
    Dim i As Long
    
    'By Delay
    
    For i = 2 To rc.Rows.Count
        Category = rc.Cells(i, rcCategory).Value
        Delay_mins = rc.Cells(i, rcDelay_mins).Value
        dictC(Category) = dictC(Category) + Delay_mins
        
    Next i
       
    
    ' return dictionary
    Set ReadCatData = dictC
    
    
End Function


    
   
    ' Write Delay Data
Private Sub WriteCatData(ByVal dict As Dictionary)
    
    Sheets("By Categories").Cells(wrCatStartRow, wcDelay_mins).CurrentRegion.Offset(1).ClearContents
        
    Dim row As Long
    row = wrCatStartRow
        
    Dim key As Variant, amount As Long
    For Each key In dict
        
        Sheets("By Categories").Cells(row, wcItemNo) = row - 1
        Sheets("By Categories").Cells(row, wcCategory).Value = key
        Sheets("By Categories").Cells(row, wcDelay_mins).Value = dict(key)
        
        row = row + 1
        
    Next key
    
    
End Sub
