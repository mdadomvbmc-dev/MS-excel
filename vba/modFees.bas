Attribute VB_Name = "modFees"
Option Explicit

Public Sub SavePayment()
    Dim r As Long, fid As String, rcpt As String
    Dim sid As String, amt As Variant, d As Variant
    Dim idx As Variant
    On Error GoTo eh
    sid = Trim(NameValue("FC_SID"))
    amt = Range("FC_AMT").Value
    d = Range("FC_DATE").Value
    If sid = "" Or Not IsNumeric(amt) Or CDbl(amt) <= 0 Or Not IsDate(d) _
       Or NameValue("FC_TYPE") = "" Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    idx = Application.Match(sid, Range("STU_ID"), 0)
    If IsError(idx) Then
        MsgBox GetString("MSG_NOT_FOUND"), vbExclamation, "BEMS"
        Exit Sub
    End If
    fid = NextID("FEE", "FEE-")
    rcpt = NextID("RECEIPT", "FEE-RCP-")
    r = NextRow("STUDENT_FEES", 4)
    With ThisWorkbook.Worksheets("STUDENT_FEES")
        .Cells(r, 1).Value = fid
        .Cells(r, 2).Value = "PAYMENT"
        .Cells(r, 3).Value = sid
        .Cells(r, 4).Value = Range("STU_NAMEBN").Cells(CLng(idx), 1).Value
        .Cells(r, 5).Value = Range("STU_CLS").Cells(CLng(idx), 1).Value
        .Cells(r, 6).Value = Range("STU_SES").Cells(CLng(idx), 1).Value
        .Cells(r, 7).Value = NameValue("FC_TYPE")
        .Cells(r, 8).Value = Range("FC_MONTH").Value
        .Cells(r, 9).Value = 0
        .Cells(r, 10).Value = 0
        .Cells(r, 11).Value = CDbl(amt)
        .Cells(r, 12).Value = CDate(d)
        .Cells(r, 13).Value = NameValue("FC_METHOD")
        .Cells(r, 14).Value = rcpt
    End With
    LogActivity "SAVE_PAYMENT", "FEE_COLLECTION", rcpt, sid & " : " & CStr(amt)
    MsgBox GetString("MSG_PAY_OK") & vbCrLf & rcpt, vbInformation, "BEMS"
    ClearNamedCells Array("FC_SID", "FC_TYPE", "FC_MONTH", "FC_AMT", "FC_METHOD")
    Range("FC_DATE").Value = Date
    Exit Sub
eh:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub GenerateMonthlyFees()
    Dim ses As String, ft As String, m As String, amt As Variant
    Dim last As Long, r As Long, tr As Long, cnt As Long
    Dim sid As String, feeID As String
    Dim db As Worksheet
    On Error GoTo eh
    ses = InputBox("Session:", "BEMS", NameValue("SET_SESSION"))
    ft = InputBox("Fee type:", "BEMS", CStr(Range("FEE_TYPE_LIST").Cells(2, 1).Value))
    m = InputBox("Month (1-12):", "BEMS", CStr(Month(Date)))
    amt = InputBox("Amount per student:", "BEMS", "0")
    If ses = "" Or ft = "" Or m = "" Or Not IsNumeric(amt) Then Exit Sub
    If MsgBox(GetString("MSG_CONFIRM_EDIT"), vbYesNo + vbQuestion, "BEMS") = vbNo Then Exit Sub
    Set db = ThisWorkbook.Worksheets("STUDENT_FEES")
    last = ThisWorkbook.Worksheets("STUDENT_DATABASE").Cells(1048576, 1).End(xlUp).Row
    BatchOn
    For r = 4 To last
        With ThisWorkbook.Worksheets("STUDENT_DATABASE")
            If CStr(.Cells(r, 12).Value) = Range("STU_STATUS_LIST").Cells(1, 1).Value _
               And CStr(.Cells(r, 13).Value) = ses Then
                sid = CStr(.Cells(r, 1).Value)
                If Application.CountIfs(Range("FEE_SID"), sid, Range("FEE_TYPE"), ft, _
                                        Range("FEE_MONTH"), CDbl(m), Range("FEE_TXNTYPE"), "CHARGE", _
                                        Range("FEE_SES"), ses) = 0 Then
                    tr = NextRow("STUDENT_FEES", 4)
                    feeID = NextID("FEE", "FEE-")
                    db.Cells(tr, 1).Value = feeID
                    db.Cells(tr, 2).Value = "CHARGE"
                    db.Cells(tr, 3).Value = sid
                    db.Cells(tr, 4).Value = .Cells(r, 4).Value
                    db.Cells(tr, 5).Value = .Cells(r, 14).Value
                    db.Cells(tr, 6).Value = ses
                    db.Cells(tr, 7).Value = ft
                    db.Cells(tr, 8).Value = CDbl(m)
                    db.Cells(tr, 9).Value = CDbl(amt)
                    db.Cells(tr, 10).Value = 0
                    db.Cells(tr, 11).Value = 0
                    cnt = cnt + 1
                End If
            End If
        End With
    Next r
    BatchOff
    LogActivity "GENERATE_MONTHLY_FEES", "STUDENT_FEES", ft, ses & " month " & m & " (" & cnt & ")"
    MsgBox cnt & " " & GetString("MSG_TXN_OK"), vbInformation, "BEMS"
    Exit Sub
eh:
    BatchOff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub PrintReceipt()
    On Error Resume Next
    PrintSheet "FEE_COLLECTION"
End Sub
