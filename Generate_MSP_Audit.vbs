Option Explicit

Dim objFSO, objExcel, objWorkbook, objSheet
Dim strBasePath, strCsvPath, strPdfPath, strXlsxPath
Dim lastRow, summaryRow

' --- Define Paths ---
strBasePath = "C:\MSP_Automation\"
strCsvPath  = strBasePath & "loans_daily.csv"
strPdfPath  = strBasePath & "Output\Daily_Loan_Audit_Report.pdf"
strXlsxPath = strBasePath & "Output\Daily_Loan_Audit_Report.xlsx"

Set objFSO = CreateObject("Scripting.FileSystemObject")

' Verify CSV exists
If Not objFSO.FileExists(strCsvPath) Then
    MsgBox "Error: CSV data source not found at " & strCsvPath, vbCritical, "MSP Automation Error"
    WScript.Quit
End If

' --- Initialize Hidden Excel Instance ---
Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = False
objExcel.DisplayAlerts = False

' Open the CSV
Set objWorkbook = objExcel.Workbooks.Open(strCsvPath)
Set objSheet = objWorkbook.Sheets(1)

' Find the last used row in Column A
lastRow = objSheet.Cells(objSheet.Rows.Count, "A").End(-4162).Row ' -4162 = xlUp

' --- Format Header Row ---
With objSheet.Range("A1:F1")
    .Font.Bold = True
    .Font.Color = RGB(255, 255, 255)
    .Interior.Color = RGB(15, 32, 67) ' Navy Blue
    .HorizontalAlignment = -4108       ' -4108 = xlCenter
End With

' --- Format Currency Columns ---
objSheet.Range("C2:C" & lastRow).NumberFormat = "$#,##0.00"
objSheet.Range("D2:D" & lastRow).NumberFormat = "$#,##0.00"

' --- Highlight Negative Escrow Balances (Audit Exception) ---
Dim i, escrowVal
For i = 2 To lastRow
    escrowVal = objSheet.Cells(i, 4).Value
    If IsNumeric(escrowVal) And escrowVal < 0 Then
        objSheet.Cells(i, 4).Interior.Color = RGB(255, 199, 206) ' Light Red
        objSheet.Cells(i, 4).Font.Color = RGB(156, 0, 6)         ' Dark Red Text
        objSheet.Cells(i, 6).Value = "ACTION REQUIRED"
        objSheet.Cells(i, 6).Font.Bold = True
    End If
Next

' --- Add Summary Audit KPI Section ---
summaryRow = lastRow + 2
objSheet.Cells(summaryRow, 2).Value = "Total Servicing Portfolio:"
objSheet.Cells(summaryRow, 2).Font.Bold = True
objSheet.Cells(summaryRow, 3).Formula = "=SUM(C2:C" & lastRow & ")"
objSheet.Cells(summaryRow, 3).Font.Bold = True
objSheet.Cells(summaryRow, 3).NumberFormat = "$#,##0.00"

summaryRow = summaryRow + 1
objSheet.Cells(summaryRow, 2).Value = "Total Shortage / Delinquencies:"
objSheet.Cells(summaryRow, 2).Font.Bold = True
objSheet.Cells(summaryRow, 3).Formula = "=COUNTIF(D2:D" & lastRow & ", ""<0"")"
objSheet.Cells(summaryRow, 3).Font.Bold = True

' Auto-fit columns
objSheet.Columns("A:F").AutoFit

' --- Export PDF & Save Clean XLSX ---
' ExportAsFixedFormat Type 0 = xlTypePDF
objSheet.ExportAsFixedFormat 0, strPdfPath

' Save formatted workbook
objWorkbook.SaveAs strXlsxPath, 51 ' 51 = xlOpenXMLWorkbook (.xlsx)

' --- Cleanup ---
objWorkbook.Close False
objExcel.Quit

Set objSheet = Nothing
Set objWorkbook = Nothing
Set objExcel = Nothing
Set objFSO = Nothing

MsgBox "Audit complete! PDF and XLSX reports generated in C:\MSP_Automation\Output\", vbInformation, "MSP Batch Task Success"