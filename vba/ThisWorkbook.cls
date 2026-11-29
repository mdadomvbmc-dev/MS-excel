VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next
    modNavigation.EnsureButtons
    Application.Goto ThisWorkbook.Worksheets("HOME").Range("A1"), True
    If UCase(CStr(Range("SET_WELCOME").Value)) = "YES" Then
        MsgBox GetString("MSG_WELCOME"), vbInformation, "BEMS"
    End If
End Sub
