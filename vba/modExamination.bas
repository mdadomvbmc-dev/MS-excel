Attribute VB_Name = "modExamination"
Option Explicit

Public Sub SaveMarks()
    Dim ws As Worksheet, db As Worksheet
    Dim r As Long, cnt As Long, updated As Long
    Dim ses As String, cls As String, sec As String, subj As String
    Dim idx As Variant, examID As String, subjID As String
    Dim fm As Double, key As String
    Dim sid As String, obt As Variant, absFlag As String
    Dim tr As Long, confirmed As Boolean
    On Error GoTo eh
    Set ws = ThisWorkbook.Worksheets("MARKS_ENTRY")
    Set db = ThisWorkbook.Worksheets("MARKS_DATABASE")
    ses = NameValue("ME_SES")
    cls = NameValue("ME_CLASS")
    sec = NameValue("ME_SEC")
    subj = NameValue("ME_SUBJ")
    If ses = "" Or cls = "" Or subj = "" Or NameValue("ME_EXAM") = "" Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    idx = Application.Match(NameValue("ME_EXAM"), Range("EXAM_NAME"), 0)
    If IsError(idx) Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    examID = CStr(Range("EXAM_ID").Cells(CLng(idx), 1).Value)
    idx = Application.Match(cls & "|" & subj, Range("SUBJ_KEY"), 0)
    If IsError(idx) Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    subjID = CStr(Range("SUBJ_ID").Cells(CLng(idx), 1).Value)
    fm = CDbl(Range("SUBJ_FULL").Cells(CLng(idx), 1).Value)
    For r = 7 To 106
        sid = CStr(ws.Cells(r, 2).Value)
        If sid <> "" Then
            obt = ws.Cells(r, 5).Value
            absFlag = UCase(Trim(CStr(ws.Cells(r, 6).Value)))
            If absFlag <> "Y" And IsNumeric(obt) Then
                If CDbl(obt) > fm Then
                    MsgBox GetString("MSG_INVALID_MARKS") & vbCrLf & sid, vbExclamation, "BEMS"
                    Exit Sub
                End If
            End If
        End If
    Next r
    BatchOn
    For r = 7 To 106
        sid = CStr(ws.Cells(r, 2).Value)
        If sid <> "" Then
            obt = ws.Cells(r, 5).Value
            absFlag = UCase(Trim(CStr(ws.Cells(r, 6).Value)))
            If absFlag = "Y" Or IsNumeric(obt) Then
                key = examID & "|" & subjID & "|" & sid
                idx = Application.Match(key, Range("MRK_KEY"), 0)
                If Not IsError(idx) Then
                    If Not confirmed Then
                        BatchOff
                        If MsgBox(GetString("MSG_EDIT_MARKS"), vbYesNo + vbQuestion, "BEMS") <> vbYes Then
                            Exit Sub
                        End If
                        BatchOn
                        confirmed = True
                    End If
                    db.Cells(3 + CLng(idx), 11).Value = fm
                    If absFlag = "Y" Then
                        db.Cells(3 + CLng(idx), 12).Value = ""
                        db.Cells(3 + CLng(idx), 13).Value = "Y"
                    Else
                        db.Cells(3 + CLng(idx), 12).Value = CDbl(obt)
                        db.Cells(3 + CLng(idx), 13).Value = "N"
                    End If
                    updated = updated + 1
                Else
                    tr = NextRow("MARKS_DATABASE", 4)
                    db.Cells(tr, 1).Value = NextID("MARKS", "MRK-")
                    db.Cells(tr, 2).Value = examID
                    db.Cells(tr, 3).Value = NameValue("ME_EXAM")
                    db.Cells(tr, 4).Value = ses
                    db.Cells(tr, 5).Value = cls
                    db.Cells(tr, 6).Value = sec
                    db.Cells(tr, 7).Value = subjID
                    db.Cells(tr, 8).Value = subj
                    db.Cells(tr, 9).Value = sid
                    db.Cells(tr, 10).Value = ws.Cells(r, 1).Value
                    db.Cells(tr, 11).Value = fm
                    If absFlag = "Y" Then
                        db.Cells(tr, 12).Value = ""
                        db.Cells(tr, 13).Value = "Y"
                    Else
                        db.Cells(tr, 12).Value = CDbl(obt)
                        db.Cells(tr, 13).Value = "N"
                    End If
                    cnt = cnt + 1
                End If
            End If
        End If
    Next r
    BatchOff
    LogActivity "SAVE_MARKS", "MARKS_ENTRY", examID & "/" & subjID, cnt & " new, " & updated & " updated"
    MsgBox GetString("MSG_MARKS_OK") & " (" & cnt & " new, " & updated & " updated)", vbInformation, "BEMS"
    Exit Sub
eh:
    BatchOff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub ClearMarksEntry()
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("MARKS_ENTRY")
    For r = 7 To 106
        If ws.Cells(r, 2).Value <> "" Then
            ws.Cells(r, 5).Value = ""
            ws.Cells(r, 6).Value = "N"
        End If
    Next r
End Sub

Public Sub PrintMarksRegister()
    On Error Resume Next
    PrintSheet "MARKS_ENTRY"
End Sub
