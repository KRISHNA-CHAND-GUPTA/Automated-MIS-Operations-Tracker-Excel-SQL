Sub GenerateExecutiveMISReport()
    ' =========================================================================
    ' VBA Macro: Refresh Data Connections, Format MIS Summary & Export to PDF
    ' =========================================================================
    Dim ws As Worksheet
    Dim reportPath As String
    
    Application.ScreenUpdating = False
    
    ' 1. Refresh all SQL / Power Query data connections
    ThisWorkbook.RefreshAll
    DoEvents
    
    ' 2. Auto-fit columns and apply clean formatting on Summary sheet
    Set ws = ThisWorkbook.Sheets("Executive_Summary")
    ws.Cells.EntireColumn.AutoFit
    ws.Range("A1:H1").Font.Bold = True
    
    ' 3. Export formatted MIS report as a dated PDF
    reportPath = ThisWorkbook.Path & "\MIS_Summary_" & Format(Date, "yyyy-mm-dd") & ".pdf"
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=reportPath, Quality:=xlQualityStandard
    
    Application.ScreenUpdating = True
    MsgBox "MIS Report refreshed and exported successfully to: " & reportPath, vbInformation, "MIS Automation"
End Sub
