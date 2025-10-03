Attribute VB_Name = "modDictFreq"
Option Explicit
Enum ReadFreqColumns

    rcDelay_General = 5
    rcTime_Taken
    rcFreq
    
End Enum

Enum WriteFreqColumns

    wcItemNo = 1
    wcDelay_General
    wcFreq
        
End Enum

Enum WriteFreqRow

    wrfHeader = 1
    wrfStartRow
    
End Enum
    
    

Public Sub freqDataTabulations()
    
    Dim dictF As Dictionary
    
    ' Read Frequency Data
    Set dictF = ReadFreqData
    
    Debug.Assert Not (dictF Is Nothing)
    Debug.Assert dictF.Count > 0
    
    ' Write Frequency Data
    Call WriteFreqData(dictF)
   
    
End Sub

    ' Read Data by Frequency
Private Function ReadFreqData() As Dictionary
    
    Dim dictF As New Dictionary
    Dim rg As Range
    Set rg = Sheets("Classification").Range("a1").CurrentRegion
    
    Dim Delay_General As String
    Dim Freq As Long
        
    Dim i As Long
    
    'By Delay
    
    For i = 2 To rg.Rows.Count
        Delay_General = rg.Cells(i, rcDelay_General).Value
        Freq = rg.Cells(i, rcFreq).Value
        dictF(Delay_General) = dictF(Delay_General) + Freq
        
    Next i
       
    
    ' return dictionary
    Set ReadFreqData = dictF
    
    
End Function
   

    
   
    ' Write Frequency Data
Private Sub WriteFreqData(ByVal dict As Dictionary)
    
    Sheets("By Stops").Cells(wrStartRow, wcFreq).CurrentRegion.Offset(1).ClearContents
        
    Dim row As Long
    row = wrfStartRow
        
    Dim key As Variant
    For Each key In dict
        
        Sheets("By Stops").Cells(row, wcItemNo) = row - 1
        Sheets("By Stops").Cells(row, wcDelay_General).Value = key
        Sheets("By Stops").Cells(row, wcFreq).Value = dict(key)
        
        row = row + 1
        
    Next key
    
    
End Sub


