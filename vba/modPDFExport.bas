Attribute VB_Name = "modPDFExport"
Option Explicit

Public Function ExportSheetPDF(ByVal sheetName As String, ByVal defaultName As String) As Boolean
    Dim ws As Worksheet, f As Variant
    On Error GoTo eh
    Set ws = ThisWorkbook.Worksheets(sheetName)
    f = Application.GetSaveAsFilename(defaultName, "PDF (*.pdf), *.pdf")
    If VarType(f) = vbBoolean Then Exit Function
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=CStr(f), _
        Quality:=xlQualityStandard, IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, OpenAfterPublish:=False
    ExportSheetPDF = True
    MsgBox GetString("MSG_PDF_OK"), vbInformation, "BEMS"
    Exit Function
eh:
    MsgBox GetString("MSG_PDF_ADDIN"), vbExclamation, "BEMS"
    ExportSheetPDF = False
End Function

Public Sub ExportProfilePDF()
    Dim sid As String
    sid = NameValue("P360_STU")
    If ExportSheetPDF("STUDENT_PROFILE_360", "BEMS_Profile_" & sid & ".pdf") Then
        LogActivity "EXPORT_PDF", "STUDENT_PROFILE_360", sid, ""
    End If
End Sub

Public Sub ExportMarksheetPDF()
    Dim sid As String
    sid = NameValue("MS_STU")
    If ExportSheetPDF("MARKSHEET", "BEMS_Marksheet_" & sid & ".pdf") Then
        LogActivity "EXPORT_PDF", "MARKSHEET", sid, ""
    End If
End Sub

Public Sub ExportReportPDF()
    Dim wsName As String
    wsName = ActiveSheet.Name
    If ExportSheetPDF(wsName, "BEMS_Report_" & wsName & ".pdf") Then
        LogActivity "EXPORT_PDF", wsName, "", ""
    End If
End Sub
