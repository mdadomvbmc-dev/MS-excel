Attribute VB_Name = "modAttendance"
Option Explicit

Public Sub MarkAllPresent()
    SetAllStatus 1
End Sub

Public Sub MarkAllAbsent()
    SetAllStatus 2
End Sub

Private Sub SetAllStatus(ByVal listIndex As Long)
    Dim r As Long, lbl As String, cnt As Long
    On Error GoTo eh
    If NameValue("AE_CLASS") = "" Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    lbl = CStr(Range("ATT_STATUS_LIST").Cells(listIndex, 1).Value)
    For r = 8 To 107
        If ThisWorkbook.Worksheets("ATTENDANCE_ENTRY").Cells(r, 2).Value <> "" Then
            ThisWorkbook.Worksheets("ATTENDANCE_ENTRY").Cells(r, 4).Value = lbl
            cnt = cnt + 1
        End If
    Next r
    MsgBox cnt & " x " & lbl, vbInformation, "BEMS"
    Exit Sub
eh:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub SaveAttendance()
    Dim ws As Worksheet, db As Worksheet
    Dim r As Long, cnt As Long, dupCount As Long
    Dim ses As String, cls As String, sec As String
    Dim d As Variant, key As String, idx As Variant
    Dim sid As String, nm As String, lbl As String, code As String
    Dim tr As Long, firstDup As Long
    On Error GoTo eh
    Set ws = ThisWorkbook.Worksheets("ATTENDANCE_ENTRY")
    Set db = ThisWorkbook.Worksheets("ATTENDANCE_DATABASE")
    ses = NameValue("AE_SES")
    cls = NameValue("AE_CLASS")
    sec = NameValue("AE_SEC")
    d = Range("AE_DATE").Value
    If ses = "" Or cls = "" Or Not IsDate(d) Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    For r = 8 To 107
        If ws.Cells(r, 2).Value <> "" Then cnt = cnt + 1
    Next r
    If cnt = 0 Then
        MsgBox GetString("MSG_NO_DATA"), vbInformation, "BEMS"
        Exit Sub
    End If
    If CountHol(d) > 0 Or InStr("|" & NameValue("SET_WEEKLY_HOLIDAYS") & "|", "|" & Weekday(d) & "|") > 0 Then
        MsgBox GetString("MSG_ATT_WARN"), vbExclamation, "BEMS"
        Exit Sub
    End If
    key = CStr(ws.Cells(8, 2).Value) & "|" & Format(d, "yyyy-mm-dd") & "|" & ses
    idx = Application.Match(key, Range("ATT_KEY"), 0)
    If Not IsError(idx) Then
        If MsgBox(GetString("MSG_ATT_DUP"), vbYesNo + vbQuestion, "BEMS") <> vbYes Then
            Exit Sub
        End If
        firstDup = CLng(idx)
    End If
    BatchOn
    For r = 8 To 107
        sid = CStr(ws.Cells(r, 2).Value)
        If sid <> "" Then
            nm = CStr(ws.Cells(r, 3).Value)
            lbl = CStr(ws.Cells(r, 4).Value)
            code = AttCodeForLabel(lbl)
            key = sid & "|" & Format(d, "yyyy-mm-dd") & "|" & ses
            idx = Application.Match(key, Range("ATT_KEY"), 0)
            If Not IsError(idx) Then
                db.Cells(1 + CLng(idx), 4).Value = cls
                db.Cells(1 + CLng(idx), 5).Value = sec
                db.Cells(1 + CLng(idx), 7).Value = nm
                db.Cells(1 + CLng(idx), 8).Value = code
                LogActivity "EDIT_ATTENDANCE", "ATTENDANCE_DATABASE", sid, Format(d, "yyyy-mm-dd") & " = " & code
            Else
                tr = NextRow("ATTENDANCE_DATABASE", 2)
                db.Cells(tr, 1).Value = NextID("ATTENDANCE", "ATT-")
                db.Cells(tr, 2).Value = CDate(d)
                db.Cells(tr, 3).Value = ses
                db.Cells(tr, 4).Value = cls
                db.Cells(tr, 5).Value = sec
                db.Cells(tr, 6).Value = sid
                db.Cells(tr, 7).Value = nm
                db.Cells(tr, 8).Value = code
            End If
        End If
    Next r
    BatchOff
    LogActivity "SAVE_ATTENDANCE", "ATTENDANCE_ENTRY", cls, Format(d, "yyyy-mm-dd") & " (" & ses & ")"
    MsgBox GetString("MSG_ATT_OK"), vbInformation, "BEMS"
    Exit Sub
eh:
    BatchOff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Private Function CountHol(ByVal d As Variant) As Long
    On Error Resume Next
    CountHol = Application.CountIf(Range("HOL_DATE"), d)
End Function

Public Sub PrintAttendanceRegister()
    On Error Resume Next
    PrintSheet "ATTENDANCE_ENTRY"
End Sub
