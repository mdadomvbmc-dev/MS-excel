Attribute VB_Name = "modNavigation"
Option Explicit

Public Sub GoHome()
    On Error Resume Next
    Application.Goto ThisWorkbook.Worksheets("HOME").Range("A1"), True
End Sub

Public Sub EnsureButtons()
    Dim specs As Variant, i As Long
    Dim ws As Worksheet, rng As Range, btn As Button
    specs = Array( _
        Array("STUDENT_ADMISSION", "B22", "SAVE STUDENT", "SaveStudent"), _
        Array("STUDENT_ADMISSION", "D22", "UPDATE STUDENT", "UpdateStudent"), _
        Array("STUDENT_ADMISSION", "G22", "CLEAR FORM", "ClearAdmissionForm"), _
        Array("STUDENT_PROFILE_360", "A44", "PRINT PROFILE", "PrintProfile"), _
        Array("STUDENT_PROFILE_360", "C44", "EXPORT PDF", "ExportProfilePDF"), _
        Array("STUDENT_PROFILE_360", "A46", "INSERT PHOTO", "InsertStudentPhoto"), _
        Array("ATTENDANCE_ENTRY", "A6", "MARK ALL PRESENT", "MarkAllPresent"), _
        Array("ATTENDANCE_ENTRY", "B6", "MARK ALL ABSENT", "MarkAllAbsent"), _
        Array("ATTENDANCE_ENTRY", "C6", "SAVE ATTENDANCE", "SaveAttendance"), _
        Array("ATTENDANCE_ENTRY", "F6", "PRINT REGISTER", "PrintAttendanceRegister"), _
        Array("MARKS_ENTRY", "A5", "SAVE MARKS", "SaveMarks"), _
        Array("MARKS_ENTRY", "B5", "CLEAR ENTRY", "ClearMarksEntry"), _
        Array("MARKS_ENTRY", "F5", "PRINT REGISTER", "PrintMarksRegister"), _
        Array("RESULT_PROCESSING", "D3", "PROCESS RESULTS", "ProcessResults"), _
        Array("RESULT_PROCESSING", "F3", "OVERRIDE ELIGIBILITY", "OverrideEligibility"), _
        Array("FEE_COLLECTION", "B8", "SAVE PAYMENT", "SavePayment"), _
        Array("FEE_COLLECTION", "D8", "PRINT RECEIPT", "PrintReceipt"), _
        Array("SALARY_MANAGEMENT", "N3", "RECORD INCOME", "RecordSalaryIncome"), _
        Array("FINANCE_SEARCH", "J4", "EXPORT CSV", "ExportFinanceSearchCSV"), _
        Array("HOME", "B23", "MAKE BACKUP", "MakeBackup"))
    On Error Resume Next
    For i = LBound(specs) To UBound(specs)
        Set ws = ThisWorkbook.Worksheets(CStr(specs(i)(0)))
        Set rng = ws.Range(CStr(specs(i)(1)))
        For Each btn In ws.Buttons
            If Not Intersect(btn.TopLeftCell, rng) Is Nothing Then btn.Delete
        Next
        Set btn = ws.Buttons.Add(rng.Left, rng.Top, rng.Width, rng.Height)
        btn.OnAction = CStr(specs(i)(3))
        btn.Caption = CStr(specs(i)(2))
        btn.Font.Size = 9
        btn.Font.Bold = True
    Next
End Sub
