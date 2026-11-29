Attribute VB_Name = "modReports"
Option Explicit

Public Sub PrintSheet(ByVal sheetName As String)
    On Error Resume Next
    ThisWorkbook.Worksheets(sheetName).PrintOut Copies:=1
End Sub

Public Sub PrintProfile()
    PrintSheet "STUDENT_PROFILE_360"
End Sub

Public Sub PrintMarksheet()
    PrintSheet "MARKSHEET"
End Sub

Public Sub PrintAttendanceRegister()
    PrintSheet "ATTENDANCE_ENTRY"
End Sub

Public Sub ExportResultCSV()
    Dim ws As Worksheet, f As Variant, ff As Integer
    Dim i As Long, c As Long, s As String, line As String, last As Long
    On Error GoTo eh
    Set ws = ThisWorkbook.Worksheets("RESULT_PROCESSING")
    f = Application.GetSaveAsFilename("BEMS_Result_Report.csv", "CSV (*.csv), *.csv")
    If VarType(f) = vbBoolean Then Exit Sub
    last = ws.Cells(1048576, 1).End(xlUp).Row
    If last < 3 Then
        MsgBox GetString("MSG_NO_DATA"), vbInformation, "BEMS"
        Exit Sub
    End If
    ff = FreeFile
    Open CStr(f) For Output As #ff
    For i = 3 To last
        line = ""
        For c = 1 To 17
            s = CStr(ws.Cells(i, c).Value)
            line = line & IIf(c > 1, ",", "") & """" & Replace(s, """", """""") & """"
        Next c
        Print #ff, line
    Next i
    Close #ff
    LogActivity "EXPORT_CSV", "RESULT_PROCESSING", "", last - 3 & " rows"
    MsgBox GetString("MSG_PDF_OK"), vbInformation, "BEMS"
    Exit Sub
eh:
    If ff > 0 Then Close #ff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub
