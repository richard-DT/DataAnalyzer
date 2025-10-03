Attribute VB_Name = "modDictDelay"
Option Explicit
Enum ReadColumns

    rcDelay_General = 5
    rcDelay_mins
    rcFreq
    
    
End Enum

Enum WriteColumns

    wcItemNo = 1
    wcDelay_General
    wcDelay_mins
    wcFreq
    
End Enum

Enum WriteRow

    wrHeader = 1
    wrStartRow
    
End Enum
    
    

Public Sub DelayDataTabulations()
    
    Dim dict As Dictionary
    
    ' Read Delay Data
    Set dict = ReadDelayData
    
    Debug.Assert Not (dict Is Nothing)
    Debug.Assert dict.Count > 0
    
    ' Write Delay Data
    Call WriteDelayData(dict)
    
End Sub

    ' Read Data by Delay
Private Function ReadDelayData() As Dictionary
    
    Dim dict As New Dictionary
    Dim rg As Range
    Set rg = Sheets("Classification").Range("a1").CurrentRegion
    
    Dim Delay_General As String
    Dim Delay_mins As Long
        
    Dim i As Long
    
    'By Delay
    
    For i = 2 To rg.Rows.Count
        Delay_General = rg.Cells(i, rcDelay_General).Value
        Delay_mins = rg.Cells(i, rcDelay_mins).Value
        dict(Delay_General) = dict(Delay_General) + Delay_mins
        
    Next i
       
    
    ' return dictionary
    Set ReadDelayData = dict
    
    
End Function


    
   
    ' Write Delay Data
Private Sub WriteDelayData(ByVal dict As Dictionary)
    
    Sheets("By Delay").Cells(wrStartRow, wcDelay_mins).CurrentRegion.Offset(1).ClearContents
        
    Dim row As Long
    row = wrStartRow
        
    Dim key As Variant, amount As Long
    For Each key In dict
        
        Sheets("By Delay").Cells(row, wcItemNo) = row - 1
        Sheets("By Delay").Cells(row, wcDelay_General).Value = key
        Sheets("By Delay").Cells(row, wcDelay_mins).Value = dict(key)
        
        row = row + 1
        
    Next key
    
    
End Sub


