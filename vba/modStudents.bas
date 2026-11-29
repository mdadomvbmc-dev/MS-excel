Attribute VB_Name = "modStudents"
Option Explicit

Private Function AdmissionWriteOrder() As Variant
    AdmissionWriteOrder = Array( _
        "ADM_SES", "ADM_CLS", "ADM_SEC", "ADM_GRP", "ADM_SHIFT", _
        "ADM_ADMNO", "ADM_ROLL", "ADM_NAMEBN", "ADM_NAMEEN", "ADM_GENDER", _
        "ADM_DOB", "ADM_BLOOD", "ADM_NATION", "ADM_RELIGION", "ADM_DATE", _
        "ADM_FNAME", "ADM_FMOB", "ADM_MNAME", "ADM_MMOB", "ADM_GNAME", _
        "ADM_GREL", "ADM_GMOB", "ADM_VILLAGE", "ADM_PO", "ADM_UNION", _
        "ADM_UPAZILA", "ADM_DIST", "ADM_PRESENT", "ADM_PERMANENT", _
        "ADM_PREVINST", "ADM_PREVCLS", "ADM_TYPE", "ADM_PHOTO", "ADM_NOTE")
End Function

Public Function ActiveStatus() As String
    On Error Resume Next
    ActiveStatus = CStr(Range("STU_STATUS_LIST").Cells(1, 1).Value)
    If ActiveStatus = "" Then ActiveStatus = "Active"
End Function

Public Sub SaveStudent()
    Dim r As Long, sid As String, i As Long
    Dim ses As String, cls As String, nm As String, admno As String
    Dim vals As Variant
    On Error GoTo eh
    ses = Trim(NameValue("ADM_SES"))
    cls = Trim(NameValue("ADM_CLS"))
    nm = Trim(NameValue("ADM_NAMEBN"))
    admno = Trim(NameValue("ADM_ADMNO"))
    If ses = "" Or cls = "" Or nm = "" Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    If admno <> "" Then
        If Application.CountIfs(Range("STU_ADMNO"), admno, Range("STU_SES"), ses) > 0 Then
            MsgBox GetString("MSG_DUP_STUDENT"), vbExclamation, "BEMS"
            Exit Sub
        End If
    End If
    sid = NextID("STUDENT", "STU-")
    r = NextRow("STUDENT_DATABASE", 4)
    vals = AdmissionWriteOrder()
    With ThisWorkbook.Worksheets("STUDENT_DATABASE")
        .Cells(r, 1).Value = sid
        For i = LBound(vals) To UBound(vals)
            .Cells(r, 2 + i).Value = Range(CStr(vals(i))).Value
        Next i
        .Cells(r, 12).Value = ActiveStatus()
        If CStr(.Cells(r, 15).Value) = "" Then .Cells(r, 15).Value = ""
        For i = 1 To 10
            .Cells(r, 36 + i).Value = NameValue("ADM_C" & Format(i, "00"))
        Next i
    End With
    LogActivity "SAVE_STUDENT", "STUDENT_ADMISSION", sid, nm & " (" & cls & " / " & ses & ")"
    MsgBox GetString("MSG_ADM_OK") & vbCrLf & sid, vbInformation, "BEMS"
    ClearAdmissionForm
    Exit Sub
eh:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub UpdateStudent()
    Dim sid As String, idx As Variant, r As Long, i As Long
    Dim vals As Variant
    On Error GoTo eh
    sid = InputBox(GetString("MSG_MISSING") & vbCrLf & "Student ID:", "BEMS", NameValue("P360_STU"))
    If Trim(sid) = "" Then Exit Sub
    idx = Application.Match(Trim(sid), Range("STU_ID"), 0)
    If IsError(idx) Then
        MsgBox GetString("MSG_NOT_FOUND"), vbExclamation, "BEMS"
        Exit Sub
    End If
    r = 3 + CLng(idx)
    If MsgBox(GetString("MSG_CONFIRM_EDIT"), vbYesNo + vbQuestion, "BEMS") = vbNo Then Exit Sub
    vals = AdmissionWriteOrder()
    With ThisWorkbook.Worksheets("STUDENT_DATABASE")
        For i = LBound(vals) To UBound(vals)
            If CStr(Range(CStr(vals(i))).Value) <> "" Then
                .Cells(r, 2 + i).Value = Range(CStr(vals(i))).Value
            End If
        Next i
        For i = 1 To 10
            If CStr(Range("ADM_C" & Format(i, "00")).Value) <> "" Then
                .Cells(r, 36 + i).Value = Range("ADM_C" & Format(i, "00")).Value
            End If
        Next i
    End With
    LogActivity "UPDATE_STUDENT", "STUDENT_ADMISSION", Trim(sid), ""
    MsgBox GetString("MSG_ROW_UPDATED"), vbInformation, "BEMS"
    Exit Sub
eh:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub ClearAdmissionForm()
    On Error Resume Next
    ClearNamedCells Array( _
        "ADM_SES", "ADM_CLS", "ADM_SEC", "ADM_GRP", "ADM_SHIFT", "ADM_ADMNO", _
        "ADM_ROLL", "ADM_NAMEBN", "ADM_NAMEEN", "ADM_GENDER", "ADM_DOB", _
        "ADM_BLOOD", "ADM_NATION", "ADM_RELIGION", "ADM_FNAME", "ADM_FMOB", _
        "ADM_MNAME", "ADM_MMOB", "ADM_GNAME", "ADM_GREL", "ADM_GMOB", _
        "ADM_VILLAGE", "ADM_PO", "ADM_UNION", "ADM_UPAZILA", "ADM_DIST", _
        "ADM_PRESENT", "ADM_PERMANENT", "ADM_PREVINST", "ADM_PREVCLS", _
        "ADM_TYPE", "ADM_PHOTO", "ADM_NOTE", _
        "ADM_C01", "ADM_C02", "ADM_C03", "ADM_C04", "ADM_C05", "ADM_C06", _
        "ADM_C07", "ADM_C08", "ADM_C09", "ADM_C10")
    Range("ADM_DATE").Value = Date
End Sub

Public Sub SearchStudents()
    Dim s As String
    On Error Resume Next
    s = InputBox("Search name / Student ID / roll:", "BEMS")
    If Trim(s) = "" Then Exit Sub
    Application.Goto ThisWorkbook.Worksheets("STUDENT_DATABASE").Range("A1"), True
    ThisWorkbook.Worksheets("STUDENT_DATABASE").Range("A3").AutoFilter _
        Field:=4, Criteria1:="*" & s & "*", Operator:=xlOr, Criteria2:=s
End Sub

Public Sub InsertStudentPhoto()
    Dim sid As String, idx As Variant, r As Long, f As Variant
    Dim ws As Worksheet, pic As Picture, tgt As Range
    On Error GoTo eh
    sid = InputBox("Student ID:", "BEMS", NameValue("P360_STU"))
    If Trim(sid) = "" Then Exit Sub
    idx = Application.Match(Trim(sid), Range("STU_ID"), 0)
    If IsError(idx) Then
        MsgBox GetString("MSG_NOT_FOUND"), vbExclamation, "BEMS"
        Exit Sub
    End If
    f = Application.GetOpenFilename("Pictures (*.jpg;*.jpeg;*.png;*.bmp), *.jpg;*.jpeg;*.png;*.bmp")
    If VarType(f) = vbBoolean Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("STUDENT_PROFILE_360")
    For Each pic In ws.Pictures
        If pic.Name = "PIC_" & Trim(sid) Then pic.Delete
    Next
    Set tgt = ws.Range("I3")
    Set pic = ws.Pictures.Insert(CStr(f))
    pic.Name = "PIC_" & Trim(sid)
    pic.Top = tgt.Top
    pic.Left = tgt.Left
    pic.Width = 72
    If pic.Height > 90 Then pic.Height = 90
    r = 3 + CLng(idx)
    ThisWorkbook.Worksheets("STUDENT_DATABASE").Cells(r, 35).Value = CStr(f)
    LogActivity "INSERT_PHOTO", "STUDENT_PROFILE_360", Trim(sid), CStr(f)
    MsgBox GetString("MSG_PDF_OK"), vbInformation, "BEMS"
    Exit Sub
eh:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub PromoteStudents()
    Dim fromSes As String, toCls As String, toSes As String
    Dim last As Long, r As Long, cnt As Long
    On Error GoTo eh
    fromSes = InputBox("Promote students of session:", "BEMS", NameValue("SET_SESSION"))
    If Trim(fromSes) = "" Then Exit Sub
    toCls = InputBox("Target class:", "BEMS")
    toSes = InputBox("New session:", "BEMS", NameValue("SET_SESSION"))
    If Trim(toCls) = "" Or Trim(toSes) = "" Then Exit Sub
    If MsgBox(GetString("MSG_CONFIRM_EDIT"), vbYesNo + vbQuestion, "BEMS") = vbNo Then Exit Sub
    BatchOn
    last = ThisWorkbook.Worksheets("STUDENT_DATABASE").Cells(1048576, 1).End(xlUp).Row
    For r = 4 To last
        With ThisWorkbook.Worksheets("STUDENT_DATABASE")
            If CStr(.Cells(r, 13).Value) = fromSes And CStr(.Cells(r, 12).Value) = ActiveStatus() Then
                .Cells(r, 13).Value = toSes
                .Cells(r, 14).Value = toCls
                cnt = cnt + 1
            End If
        End With
    Next r
    BatchOff
    LogActivity "PROMOTE_STUDENTS", "STUDENT_DATABASE", fromSes, toCls & " @ " & toSes & " (" & cnt & ")"
    MsgBox cnt & " " & GetString("MSG_ROW_UPDATED"), vbInformation, "BEMS"
    Exit Sub
eh:
    BatchOff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub
