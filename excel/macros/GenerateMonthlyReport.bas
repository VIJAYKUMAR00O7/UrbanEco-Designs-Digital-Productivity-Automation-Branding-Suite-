
Attribute VB_Name = "GenerateMonthlyReport"
Option Explicit

Sub ExportSummaryToPDF()
    Dim ws As Worksheet
    Dim pdfPath As String
    Dim ts As String
    ts = Format(Now, "yyyymmdd_hhnn")
    
    On Error GoTo ErrHandler
    
    ' Ensure directory exists
    Dim root As String
    root = ThisWorkbook.Path
    If Dir(root & "\..\reports\exports\", vbDirectory) = "" Then
        MkDir root & "\..\reports\exports\"
    End If
    
    Set ws = ThisWorkbook.Sheets("Summary")
    pdfPath = root & "\..\reports\exports\Sales_Dashboard_" & ts & ".pdf"
    
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    
    MsgBox "Exported PDF to: " & pdfPath, vbInformation
    Exit Sub
    
ErrHandler:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub
