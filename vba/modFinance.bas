Attribute VB_Name = "modFinance"
Option Explicit

Public Sub SaveExpense()
    Dim r As Long, tid As String
    Dim cat As String, amt As Variant, d As Variant
    On Error GoTo eh
    cat = Trim(NameValue("EXP_CAT"))
    amt = Range("EXP_AMT").Value
    d = Range("EXP_DATE").Value
    If cat = "" Or Not IsNumeric(amt) Or CDbl(amt) <= 0 Or Not IsDate(d) Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    r = NextRow("FINANCE_TRANSACTIONS", 4)
    tid = NextID("TXN", "TXN-")
    With ThisWorkbook.Worksheets("FINANCE_TRANSACTIONS")
        .Cells(r, 1).Value = tid
        .Cells(r, 2).Value = CDate(d)
        .Cells(r, 3).Value = "Expense"
        .Cells(r, 4).Value = cat
        .Cells(r, 5).Value = NameValue("EXP_SUB")
        .Cells(r, 6).Value = NameValue("EXP_DESC")
        .Cells(r, 7).Value = NameValue("EXP_PAY")
        .Cells(r, 8).Value = CDbl(amt)
        .Cells(r, 9).Value = NameValue("EXP_NOTE")
        .Cells(r, 10).Value = "EXPENSE_ENTRY"
    End With
    LogActivity "SAVE_EXPENSE", "EXPENSE_ENTRY", tid, cat & " : " & CStr(amt)
    MsgBox GetString("MSG_TXN_OK") & vbCrLf & tid, vbInformation, "BEMS"
    ClearNamedCells Array("EXP_CAT", "EXP_SUB", "EXP_DESC", "EXP_AMT", "EXP_PAY", "EXP_NOTE")
    Range("EXP_DATE").Value = Date
    Exit Sub
eh:
    BatchOff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub SaveIncome()
    Dim r As Long, tid As String
    Dim cat As String, amt As Variant, d As Variant
    On Error GoTo eh
    cat = Trim(NameValue("INC_TYPE"))
    amt = Range("INC_AMT").Value
    d = Range("INC_DATE").Value
    If cat = "" Or Not IsNumeric(amt) Or CDbl(amt) <= 0 Or Not IsDate(d) Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    r = NextRow("FINANCE_TRANSACTIONS", 4)
    tid = NextID("TXN", "TXN-")
    With ThisWorkbook.Worksheets("FINANCE_TRANSACTIONS")
        .Cells(r, 1).Value = tid
        .Cells(r, 2).Value = CDate(d)
        .Cells(r, 3).Value = "Income"
        .Cells(r, 4).Value = cat
        .Cells(r, 5).Value = NameValue("INC_SRC")
        .Cells(r, 6).Value = NameValue("INC_DESC")
        .Cells(r, 7).Value = NameValue("INC_PAY")
        .Cells(r, 8).Value = CDbl(amt)
        .Cells(r, 9).Value = NameValue("INC_NOTE")
        .Cells(r, 10).Value = "INCOME_ENTRY"
    End With
    LogActivity "SAVE_INCOME", "INCOME_ENTRY", tid, cat & " : " & CStr(amt)
    MsgBox GetString("MSG_TXN_OK") & vbCrLf & tid, vbInformation, "BEMS"
    ClearNamedCells Array("INC_TYPE", "INC_SRC", "INC_DESC", "INC_AMT", "INC_PAY", "INC_NOTE")
    Range("INC_DATE").Value = Date
    Exit Sub
eh:
    BatchOff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub RecordSalaryIncome()
    Dim ws As Worksheet, last As Long, r As Long, tr As Long, tid As String
    Dim cnt As Long, salaryCat As String, payDate As Variant
    On Error GoTo eh
    Set ws = ThisWorkbook.Worksheets("SALARY_MANAGEMENT")
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If last < 4 Then
        MsgBox GetString("MSG_NO_DATA"), vbInformation, "BEMS"
        Exit Sub
    End If
    salaryCat = Range("INC_CAT_LIST").Cells(1, 1).Value
    BatchOn
    For r = 4 To last
        If CStr(ws.Cells(r, 11).Value) = "Paid" And CStr(ws.Cells(r, 14).Value) <> "SYNCED" _
           And ws.Cells(r, 2).Value <> "" And IsNumeric(ws.Cells(r, 9).Value) Then
            payDate = ws.Cells(r, 10).Value
            If Not IsDate(payDate) Then payDate = Date
            tr = NextRow("FINANCE_TRANSACTIONS", 4)
            tid = NextID("TXN", "TXN-")
            With ThisWorkbook.Worksheets("FINANCE_TRANSACTIONS")
                .Cells(tr, 1).Value = tid
                .Cells(tr, 2).Value = CDate(payDate)
                .Cells(tr, 3).Value = "Income"
                .Cells(tr, 4).Value = salaryCat
                .Cells(tr, 5).Value = ""
                .Cells(tr, 6).Value = "Salary - " & CStr(ws.Cells(r, 2).Value) & " (" & CStr(ws.Cells(r, 3).Value) & ")"
                .Cells(tr, 7).Value = "Bank"
                .Cells(tr, 8).Value = CDbl(ws.Cells(r, 9).Value)
                .Cells(tr, 9).Value = ""
                .Cells(tr, 10).Value = "SALARY"
            End With
            ws.Cells(r, 14).Value = "SYNCED"
            cnt = cnt + 1
        End If
    Next r
    BatchOff
    If cnt = 0 Then
        MsgBox GetString("MSG_NO_DATA"), vbInformation, "BEMS"
    Else
        LogActivity "RECORD_SALARY_INCOME", "SALARY_MANAGEMENT", "", cnt & " transaction(s)"
        MsgBox cnt & " " & GetString("MSG_TXN_OK"), vbInformation, "BEMS"
    End If
    Exit Sub
eh:
    BatchOff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub ExportFinanceSearchCSV()
    Dim ws As Worksheet, f As Variant, ff As Integer
    Dim i As Long, c As Long, s As String, line As String, cnt As Long
    On Error GoTo eh
    Set ws = ThisWorkbook.Worksheets("FINANCE_SEARCH")
    f = Application.GetSaveAsFilename("BEMS_Finance_Report.csv", "CSV (*.csv), *.csv")
    If VarType(f) = vbBoolean Then Exit Sub
    ff = FreeFile
    Open CStr(f) For Output As #ff
    For i = 16 To 416
        line = ""
        For c = 1 To 8
            s = CStr(ws.Cells(i, c).Value)
            line = line & IIf(c > 1, ",", "") & """" & Replace(s, """", """""") & """"
        Next c
        If i > 16 And line = String(8, """") Then
        Else
            Print #ff, line
            cnt = cnt + 1
        End If
    Next i
    Close #ff
    LogActivity "EXPORT_CSV", "FINANCE_SEARCH", "", cnt & " rows"
    MsgBox GetString("MSG_PDF_OK"), vbInformation, "BEMS"
    Exit Sub
eh:
    If ff > 0 Then Close #ff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub
