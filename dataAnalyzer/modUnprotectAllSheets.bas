Attribute VB_Name = "modUnprotectAllSheets"
Sub unprotect_all_sheets()
top:
pass = InputBox("password?")
repass = InputBox("Verify Password")
If Not (pass = repass) Then
MsgBox "password mismatch"
GoTo top
End If
For i = 1 To Worksheets.Count
Next
For Each s In ActiveWorkbook.Worksheets
s.Unprotect Password:=pass
Next
Exit Sub
oops: MsgBox "I think you have some sheets that are already unprotected. Please unprotect all sheets Before running this Macro."
End Sub

