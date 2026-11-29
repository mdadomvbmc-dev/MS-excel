Attribute VB_Name = "modAudit"
Option Explicit

Public Sub LogActivity(ByVal action As String, ByVal sheetName As String, _
                       ByVal refID As String, ByVal details As String)
    Dim r As Long
    On Error Resume Next
    r = NextRow("AUDIT_LOG", 4)
    With ThisWorkbook.Worksheets("AUDIT_LOG")
        .Cells(r, 1).Value = Now
        .Cells(r, 2).Value = Application.UserName
        .Cells(r, 3).Value = action
        .Cells(r, 4).Value = sheetName
        .Cells(r, 5).Value = refID
        .Cells(r, 6).Value = details
    End With
End Sub
