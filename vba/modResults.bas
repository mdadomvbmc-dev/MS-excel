Attribute VB_Name = "modResults"
Option Explicit

Private Function GradePoint(ByVal marks As Double) As Double
    Dim i As Long
    For i = 1 To 7
        If marks >= Range("GRADE_MIN").Cells(i, 1).Value Then
            GradePoint = CDbl(Range("GRADE_POINT").Cells(i, 1).Value)
            Exit Function
        End If
    Next i
    GradePoint = 0
End Function

Private Function GradeLetter(ByVal marks As Double) As String
    Dim i As Long
    For i = 1 To 7
        If marks >= Range("GRADE_MIN").Cells(i, 1).Value Then
            GradeLetter = CStr(Range("GRADE_LETTER").Cells(i, 1).Value)
            Exit Function
        End If
    Next i
    GradeLetter = "F"
End Function

Private Function CompulsoryType() As String
    On Error Resume Next
    CompulsoryType = CStr(Range("SUBJECT_TYPE_LIST").Cells(1, 1).Value)
    If CompulsoryType = "" Then CompulsoryType = "Compulsory"
End Function

Private Function GradeTableOK() As Boolean
    Dim i As Long
    For i = 1 To 6
        If CDbl(Range("GRADE_MIN").Cells(i, 1).Value) <> CDbl(Range("GRADE_MAX").Cells(i + 1, 1).Value) + 1 Then
            GradeTableOK = False
            Exit Function
        End If
    Next i
    GradeTableOK = True
End Function

Public Sub ProcessResults()
    Dim exam As String, eidx As Variant, examID As String
    Dim ses As String, cls As String, sec As String
    Dim d As Object, aP As Object, aA As Object, aL As Object
    Dim aLe As Object, aN As Object
    Dim mrk As Variant, att As Variant, stus As Variant, subs As Variant
    Dim i As Long, j As Long, n As Long
    Dim sid As String, key As String
    Dim totObt As Double, totFull As Double, compCnt As Long, compSum As Double
    Dim optSum As Double, optMax As Double, optCnt As Long
    Dim failedComp As Long, incomplete As Boolean
    Dim gpa As Double, result As String
    Dim attPct As Double, attRecords As Long
    Dim policy As String, rankMode As String
    Dim ids() As String, gpas() As Double, tms() As Double, rowOf() As Long
    Dim order() As Long, ranks() As Long, sortArr() As Double
    Dim a As Long, b As Long, tmp As Long, tr As Long
    Dim curRank As Long, prevVal As Double
    Dim gp As Double
    On Error GoTo eh
    exam = NameValue("RP_EXAM")
    If exam = "" Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    If Not GradeTableOK() Then
        MsgBox GetString("MSG_GRADE_INVALID"), vbCritical, "BEMS"
        Exit Sub
    End If
    eidx = Application.Match(exam, Range("EXAM_NAME"), 0)
    If IsError(eidx) Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    examID = CStr(Range("EXAM_ID").Cells(CLng(eidx), 1).Value)
    ses = CStr(Range("EXAM_SES").Cells(CLng(eidx), 1).Value)
    cls = CStr(Range("EXAM_CLS").Cells(CLng(eidx), 1).Value)
    sec = CStr(Range("EXAM_SEC").Cells(CLng(eidx), 1).Value)
    policy = UCase(NameValue("SET_OPT_POLICY"))
    rankMode = UCase(NameValue("SET_RANK_MODE"))
    BatchOn
    Set d = CreateObject("Scripting.Dictionary")
    Set aP = CreateObject("Scripting.Dictionary")
    Set aA = CreateObject("Scripting.Dictionary")
    Set aL = CreateObject("Scripting.Dictionary")
    Set aLe = CreateObject("Scripting.Dictionary")
    Set aN = CreateObject("Scripting.Dictionary")
    mrk = ThisWorkbook.Worksheets("MARKS_DATABASE").Range("A4:N20003").Value
    For i = 1 To UBound(mrk, 1)
        If Len(CStr(mrk(i, 14))) > 0 Then
            d(CStr(mrk(i, 14))) = Array(CStr(mrk(i, 11)), mrk(i, 12), CStr(mrk(i, 13)))
        End If
    Next i
    att = ThisWorkbook.Worksheets("ATTENDANCE_DATABASE").Range("A2:H10005").Value
    For i = 1 To UBound(att, 1)
        sid = CStr(att(i, 6))
        If Len(sid) > 0 And Len(CStr(att(i, 8))) > 0 Then
            aN(sid) = aN(sid) + 1
            Select Case CStr(att(i, 8))
                Case "PRESENT": aP(sid) = aP(sid) + 1
                Case "ABSENT": aA(sid) = aA(sid) + 1
                Case "LATE": aL(sid) = aL(sid) + 1
                Case "LEAVE": aLe(sid) = aLe(sid) + 1
            End Select
        End If
    Next i
    stus = ThisWorkbook.Worksheets("STUDENT_DATABASE").Range("A4:BD1003").Value
    subs = ThisWorkbook.Worksheets("SUBJECT_MANAGEMENT").Range("A4:J303").Value
    ReDim ids(1 To 1000)
    ReDim gpas(1 To 1000)
    ReDim tms(1 To 1000)
    ReDim rowOf(1 To 1000)
    n = 0
    For i = 1 To UBound(stus, 1)
        sid = CStr(stus(i, 1))
        If Len(sid) > 0 And CStr(stus(i, 12)) = ActiveStatus() _
           And CStr(stus(i, 13)) = ses And CStr(stus(i, 14)) = cls _
           And (sec = "" Or CStr(stus(i, 15)) = sec) Then
            n = n + 1
            ids(n) = sid
            totObt = 0: totFull = 0: compCnt = 0: compSum = 0
            optSum = 0: optMax = 0: optCnt = 0
            failedComp = 0: incomplete = False
            For j = 1 To UBound(subs, 1)
                If Len(CStr(subs(j, 1))) > 0 And CStr(subs(j, 4)) = cls _
                   And CStr(subs(j, 10)) = "Y" Then
                    key = examID & "|" & CStr(subs(j, 1)) & "|" & sid
                    If d.Exists(key) Then
                        totFull = totFull + CDbl(d(key)(0))
                        If d(key)(2) = "Y" Then
                            If CStr(subs(j, 9)) = CompulsoryType() Then
                                failedComp = failedComp + 1
                            End If
                        ElseIf IsNumeric(d(key)(1)) Then
                            totObt = totObt + CDbl(d(key)(1))
                            gp = GradePoint(CDbl(d(key)(1)))
                            If CStr(subs(j, 9)) = CompulsoryType() Then
                                compCnt = compCnt + 1
                                compSum = compSum + gp
                                If gp = 0 Then failedComp = failedComp + 1
                            Else
                                optCnt = optCnt + 1
                                optSum = optSum + gp
                                If gp > optMax Then optMax = gp
                            End If
                        Else
                            incomplete = True
                        End If
                    Else
                        incomplete = True
                    End If
                End If
            Next j
            gpa = 0
            If compCnt > 0 Then
                If policy = "EXCLUDE" Then
                    gpa = compSum / compCnt
                ElseIf policy = "BONUS_ABOVE_2" Then
                    gpa = compSum / compCnt
                    If optMax > 2 Then gpa = gpa + (optMax - 2)
                    If gpa > 5 Then gpa = 5
                Else
                    If optCnt > 0 Then
                        gpa = (compSum + optSum) / (compCnt + optCnt)
                    Else
                        gpa = compSum / compCnt
                    End If
                End If
            End If
            gpas(n) = gpa
            tms(n) = totObt
            attRecords = 0
            If aN.Exists(sid) Then attRecords = aN(sid)
            attPct = 0
            If attRecords > 0 Then
                attPct = (aP(sid) + IIf(UCase(NameValue("SET_LATE_AS_PRESENT")) = "YES", aL(sid), 0) _
                        + IIf(UCase(NameValue("SET_LEAVE_POLICY")) = "COUNT_PRESENT", aLe(sid), 0)) / attRecords * 100
            End If
            If attRecords = 0 Then
                result = "NOT ELIGIBLE"
            ElseIf attPct < CDbl(Range("SET_MIN_ATT").Value) Then
                result = "NOT ELIGIBLE"
            ElseIf incomplete Then
                result = "INCOMPLETE"
            ElseIf failedComp > 0 Then
                result = "FAIL"
            Else
                result = "PASS"
            End If
            tr = NextRow("RESULT_PROCESSING", 4)
            rowOf(n) = tr
            With ThisWorkbook.Worksheets("RESULT_PROCESSING")
                .Cells(tr, 1).Value = NextID("RESULT", "RES-")
                .Cells(tr, 2).Value = ses
                .Cells(tr, 3).Value = exam
                .Cells(tr, 4).Value = cls
                .Cells(tr, 5).Value = sec
                .Cells(tr, 6).Value = sid
                .Cells(tr, 7).Value = CStr(stus(i, 4))
                .Cells(tr, 8).Value = CStr(stus(i, 3))
                .Cells(tr, 9).Value = totObt
                .Cells(tr, 10).Value = totFull
                .Cells(tr, 11).Value = IIf(totFull > 0, Round(totObt / totFull * 100, 2), 0)
                .Cells(tr, 12).Value = Round(gpa, 2)
                .Cells(tr, 13).Value = IIf(totFull > 0, GradeLetter(totObt / totFull * 100), "-")
                .Cells(tr, 14).Value = failedComp
                .Cells(tr, 15).Value = result
                If attRecords = 0 Then .Cells(tr, 17).Value = "NO ATTENDANCE DATA"
            End With
        End If
    Next i
    If n > 0 Then
        ReDim order(1 To n)
        ReDim ranks(1 To n)
        ReDim sortArr(1 To n)
        For i = 1 To n
            order(i) = i
            sortArr(i) = gpas(i) * 100000 + tms(i)
        Next i
        For a = 1 To n - 1
            For b = a + 1 To n
                If sortArr(order(b)) > sortArr(order(a)) Then
                    tmp = order(a): order(a) = order(b): order(b) = tmp
                End If
            Next b
        Next a
        curRank = 0
        prevVal = -1
        For i = 1 To n
            If rankMode = "DENSE" Then
                If sortArr(order(i)) <> prevVal Then curRank = curRank + 1
                ranks(order(i)) = curRank
            Else
                If sortArr(order(i)) <> prevVal Then curRank = i
                ranks(order(i)) = curRank
            End If
            prevVal = sortArr(order(i))
        Next i
        For i = 1 To n
            ThisWorkbook.Worksheets("RESULT_PROCESSING").Cells(rowOf(i), 16).Value = ranks(i)
        Next i
    End If
    BatchOff
    LogActivity "PROCESS_RESULTS", "RESULT_PROCESSING", examID, n & " students"
    MsgBox GetString("MSG_RESULT_OK") & " (" & n & ")", vbInformation, "BEMS"
    Exit Sub
eh:
    BatchOff
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub

Public Sub OverrideEligibility()
    Dim sid As String, exam As String
    Dim r As Long, last As Long, found As Long
    Dim reason As String, who As String, prev As String
    On Error GoTo eh
    sid = InputBox("Student ID:", "BEMS", NameValue("P360_STU"))
    exam = NameValue("RP_EXAM")
    If Trim(sid) = "" Or exam = "" Then
        MsgBox GetString("MSG_MISSING"), vbExclamation, "BEMS"
        Exit Sub
    End If
    last = ThisWorkbook.Worksheets("RESULT_PROCESSING").Cells(1048576, 1).End(xlUp).Row
    For r = 4 To last
        If CStr(ThisWorkbook.Worksheets("RESULT_PROCESSING").Cells(r, 6).Value) = Trim(sid) _
           And CStr(ThisWorkbook.Worksheets("RESULT_PROCESSING").Cells(r, 3).Value) = exam Then
            found = r
        End If
    Next r
    If found = 0 Then
        MsgBox GetString("MSG_NO_DATA"), vbExclamation, "BEMS"
        Exit Sub
    End If
    prev = CStr(ThisWorkbook.Worksheets("RESULT_PROCESSING").Cells(found, 15).Value)
    reason = InputBox("Reason for override:", "BEMS")
    who = InputBox("Authorized person:", "BEMS", NameValue("SET_HEAD_TEACHER"))
    If reason = "" Or who = "" Then Exit Sub
    ThisWorkbook.Worksheets("RESULT_PROCESSING").Cells(found, 15).Value = "ELIGIBLE (OVERRIDE)"
    ThisWorkbook.Worksheets("RESULT_PROCESSING").Cells(found, 17).Value = _
        "OVERRIDE: " & prev & " -> ELIGIBLE | " & reason & " | " & who & " | " & Format(Date, "yyyy-mm-dd")
    LogActivity "OVERRIDE_ELIGIBILITY", "RESULT_PROCESSING", Trim(sid), _
        "Exam: " & exam & " | Prev: " & prev & " | New: ELIGIBLE | Reason: " & reason & " | By: " & who
    MsgBox GetString("MSG_OVERRIDE_OK"), vbInformation, "BEMS"
    Exit Sub
eh:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BEMS"
End Sub
