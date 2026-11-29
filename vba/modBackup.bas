Attribute VB_Name = "modBackup"
Option Explicit

Public Sub MakeBackup()
    Dim p As String, f As String, r As Long
    On Error GoTo eh
    p = ThisWorkbook.Path
    If p = "" Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    f = "BEMS_BACKUP_" & Format(Now, "yyyy-mm-dd_hhnnss") & ".xlsm"
    ThisWorkbook.SaveCopyAs p & Application.PathSeparator & f
    r = NextRow("BACKUP_LOG", 4)
    With ThisWorkbook.Worksheets("BACKUP_LOG")
        .Cells(r, 1).Value = Now
        .Cells(r, 2).Value = f
        .Cells(r, 3).Value = p
        .Cells(r, 4).Value = Application.UserName
    End With
    LogActivity "BACKUP", "BACKUP_LOG", f, p
    MsgBox GetString("MSG_BACKUP_OK") & vbCrLf & f, vbInformation, "BEMS"
    Exit Sub
eh:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub
