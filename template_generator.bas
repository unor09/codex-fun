Attribute VB_Name = "ExecutiveTemplate"
Option Explicit

Public Sub BuildExecutiveHoursTemplate()
    Dim wsInvoice As Worksheet
    Dim wsHours As Worksheet
    Dim wsSummary As Worksheet

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    On Error Resume Next
    Worksheets("Invoice").Delete
    Worksheets("Hours").Delete
    Worksheets("Summary").Delete
    On Error GoTo 0

    Set wsInvoice = Worksheets.Add
    wsInvoice.Name = "Invoice"

    Set wsHours = Worksheets.Add(After:=wsInvoice)
    wsHours.Name = "Hours"

    Set wsSummary = Worksheets.Add(After:=wsHours)
    wsSummary.Name = "Summary"

    Application.DisplayAlerts = True

    BuildHoursSheet wsHours
    BuildSummarySheet wsSummary
    BuildInvoiceSheet wsInvoice

    Application.ScreenUpdating = True
End Sub

Private Sub BuildHoursSheet(ByVal ws As Worksheet)
    Dim headers As Variant
    Dim i As Long

    headers = Array("Date", "Regular Hours", "Delivery Hours", "Travel Hours", "Mileage (mi)", "Notes")

    For i = 0 To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
        ws.Cells(1, i + 1).Font.Bold = True
        ws.Cells(1, i + 1).Interior.Color = RGB(217, 225, 242)
    Next i

    ws.Columns("A").ColumnWidth = 14
    ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 16
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 30
End Sub

Private Sub BuildSummarySheet(ByVal ws As Worksheet)
    ws.Range("A1").Value = "Hours Summary"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ws.Range("A3").Value = "Regular Hours"
    ws.Range("A4").Value = "Delivery Hours"
    ws.Range("A5").Value = "Travel Hours"
    ws.Range("A6").Value = "Total Hours"
    ws.Range("A7").Value = "Mileage (mi)"

    ws.Range("A9").Value = "Hourly Rate ($/hr)"
    ws.Range("A10").Value = "Mileage Rate ($/mi)"
    ws.Range("A11").Value = "Labor Total ($)"
    ws.Range("A12").Value = "Mileage Reimb ($)"
    ws.Range("A13").Value = "Total Due ($)"

    ws.Range("A3:A13").Font.Bold = True

    ws.Range("B3").Formula = "=SUM(Hours!B2:B1000)"
    ws.Range("B4").Formula = "=SUM(Hours!C2:C1000)"
    ws.Range("B5").Formula = "=SUM(Hours!D2:D1000)"
    ws.Range("B6").Formula = "=SUM(B3:B5)"
    ws.Range("B7").Formula = "=SUM(Hours!E2:E1000)"

    ws.Range("B9").Value = 20
    ws.Range("B10").Value = 0.725
    ws.Range("B11").Formula = "=B6*B9"
    ws.Range("B12").Formula = "=B7*B10"
    ws.Range("B13").Formula = "=B11+B12"

    ws.Range("B9").NumberFormat = "$#,##0.00"
    ws.Range("B10").NumberFormat = "0.000"
    ws.Range("B11:B13").NumberFormat = "$#,##0.00"

    ws.Columns("A").ColumnWidth = 24
    ws.Columns("B").ColumnWidth = 16

    ws.Range("A15").Value = "Mileage rate source (IRS business rate for 2026):"
    ws.Range("A16").Value = "72.5 cents/mile"
End Sub

Private Sub BuildInvoiceSheet(ByVal ws As Worksheet)
    ws.Range("A1").Value = "Invoice"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ws.Range("A3").Value = "Client Name"
    ws.Range("A4").Value = "Invoice Number"
    ws.Range("A5").Value = "Invoice Date"
    ws.Range("A6").Value = "Service Period"

    ws.Range("A8").Value = "Total Hours"
    ws.Range("A9").Value = "Labor Total"
    ws.Range("A10").Value = "Mileage Reimb"
    ws.Range("A11").Value = "Total Due"

    ws.Range("A3:A11").Font.Bold = True

    ws.Range("B8").Formula = "=Summary!B6"
    ws.Range("B9").Formula = "=Summary!B11"
    ws.Range("B10").Formula = "=Summary!B12"
    ws.Range("B11").Formula = "=Summary!B13"

    ws.Range("B9:B11").NumberFormat = "$#,##0.00"

    ws.Columns("A").ColumnWidth = 20
    ws.Columns("B").ColumnWidth = 20
End Sub
