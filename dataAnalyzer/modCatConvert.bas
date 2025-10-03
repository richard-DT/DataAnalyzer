Attribute VB_Name = "modCatConvert"

Public Sub CatConvert()

    
    Dim lastCat As Integer
    Dim c As Integer
        
    lastCat = ActiveSheet.Cells(Rows.Count, "B").End(xlUp).row

   
        
    For c = 2 To lastCat
    
    Range("B" & c).Select
    
        If Cells(c, "B") = "PJ" Then
        Cells(c, "B") = "Process Major"
        End If
        
        If Cells(c, "B") = "PN" Then
        Cells(c, "B") = "Process Minor"
        End If
        
        If Cells(c, "B") = "ME" Then
        Cells(c, "B") = "Mechanical"
        End If
        
        If Cells(c, "B") = "PM" Then
        Cells(c, "B") = "Preventive Maintenance"
        End If
        
        If Cells(c, "B") = "EL" Then
        Cells(c, "B") = "Electrical"
        End If
        
        If Cells(c, "B") = "CH" Then
        Cells(c, "B") = "Changeover"
        End If
        
        If Cells(c, "B") = "TR" Then
        Cells(c, "B") = "Trial"
        End If
        
        If Cells(c, "B") = "OT" Then
        Cells(c, "B") = "Others"
        End If
        
        If Cells(c, "B") = "MA" Then
        Cells(c, "B") = "Material Issue"
        End If
        
    Next c
    
    Columns("D:D").Select
    Selection.EntireColumn.Hidden = True

    

End Sub

