Attribute VB_Name = "modUtilities"
Option Explicit

Public Function GetString(ByVal key As String) As String
    Dim idx As Variant, bn As String, en As String
    On Error Resume Next
    idx = Application.Match(key, Range("STR_KEY"), 0)
    On Error GoTo 0
    If IsError(idx) Then
        GetString = key
        Exit Function
    End If
    bn = CStr(Range("STR_BN").Cells(CLng(idx), 1).Value)
    en = CStr(Range("STR_EN").Cells(CLng(idx), 1).Value)
    If Len(bn) > 0 Then
        GetString = bn
    ElseIf Len(en) > 0 Then
        GetString = en
    Else
        GetString = key
    End If
End Function

Public Function NextID(ByVal counterName As String, ByVal prefix As String, _
                       Optional ByVal digits As Long = 6) As String
    Dim c As Range, n As Long
    On Error GoTo eh
    Set c = Range("CNT_" & counterName)
    n = CLng(c.Value) + 1
    c.Value = n
    NextID = prefix & Format(n, String(digits, "0"))
    Exit Function
eh:
    NextID = prefix & Format(CLng(Timer), "000000")
End Function

Public Function NextRow(ByVal sheetName As String, ByVal firstDataRow As Long) As Long
    Dim ws As Worksheet, last As Long
    Set ws = ThisWorkbook.Worksheets(sheetName)
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If last < firstDataRow - 1 Then last = firstDataRow - 1
    NextRow = last + 1
End Function

Public Function AttCodeForLabel(ByVal lbl As String) As String
    Dim idx As Variant
    On Error Resume Next
    idx = Application.Match(lbl, Range("ATT_STATUS_LIST"), 0)
    On Error GoTo 0
    If IsError(idx) Then
        AttCodeForLabel = UCase(Trim(lbl))
    Else
        AttCodeForLabel = Choose(CLng(idx), "PRESENT", "ABSENT", "LATE", "LEAVE")
    End If
End Function

Public Function AttLabelForCode(ByVal code As String) As String
    Dim pos As Long
    pos = InStr(1, "|PRESENT|ABSENT|LATE|LEAVE|", "|" & UCase(code) & "|")
    If pos > 0 Then
        AttLabelForCode = Range("ATT_STATUS_LIST").Cells(pos, 1).Value
    Else
        AttLabelForCode = code
    End If
End Function

Public Sub BatchOn()
    On Error Resume Next
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
End Sub

Public Sub BatchOff()
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Public Sub ClearNamedCells(ByVal nameList As Variant)
    Dim i As Long
    On Error Resume Next
    For i = LBound(nameList) To UBound(nameList)
        Range(CStr(nameList(i))).ClearContents
    Next
End Sub

Public Function NameValue(ByVal nm As String) As String
    On Error Resume Next
    NameValue = CStr(Range(nm).Value)
End Function
