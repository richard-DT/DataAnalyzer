Attribute VB_Name = "modReportDate"
Option Explicit

Public Sub ReportDate()

Dim frmMonth
Dim toMonth

' From Date

frmMonth = Array("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
toMonth = Array("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")



UserForm1.ComboBox1.List = frmMonth
UserForm1.ComboBox2.List = toMonth

End Sub
