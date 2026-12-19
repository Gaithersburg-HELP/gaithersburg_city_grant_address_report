Attribute VB_Name = "Totals"
'@Folder "City_Grant_Address_Report.src.totals"
Option Explicit

Private Sub writeTotalCell(ByVal rng As Range, ByVal val As Long)
    If (val <> getDefaultLongVal()) Then
        rng.Cells(1, 1).Value = val
    End If
End Sub

Private Sub writeTotalsSheet(ByVal wsheet As Worksheet, ByVal TotalOutput As TotalOutput)
    Dim rng As Range
    Set rng = getBlankRow(wsheet.Name)
    
    rng.Cells(1, 1) = "-"
    rng.Offset(1, 0).Cells(1, 1).Value = TotalOutput.title
    rng.Offset(2, 0).Cells(1, 1).Value = "Services included: " & TotalOutput.includedServices.buildList()
    rng.Offset(3, 0).Cells(1, 1).Value = "Services excluded: " & TotalOutput.excludedServices.buildList()
    
    Dim i As Long
    i = 0
    Dim row As TotalOutputRow
    For Each row In TotalOutput.totalRows.rows()
        rng.Offset(4 + i, 0).Cells(1, 1).Value = row.title
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 2), row.q1
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 3), row.q2
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 4), row.q3
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 5), row.q4
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 6), row.annual
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 7), row.jul
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 8), row.aug
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 9), row.sep
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 10), row.oct
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 11), row.nov
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 12), row.dec
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 13), row.jan
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 14), row.feb
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 15), row.mar
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 16), row.apr
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 17), row.may
        writeTotalCell rng.Offset(4 + i, 0).Cells(1, 18), row.jun
        
        i = i + 1
    Next
End Sub

Private Sub writeReportSheet(ByVal wsheet As Worksheet, ByVal TotalOutput As TotalOutput)

End Sub

Public Sub writeTotals(ByVal wsheet As Worksheet, ByVal TotalOutput As TotalOutput)
    Select Case wsheet.Name
        Case NonRxTotalsSheet.Name, RxTotalsSheet.Name
            writeTotalsSheet wsheet, TotalOutput
        Case NonRxReportSheet.Name, RxReportSheet.Name
            writeReportSheet wsheet, TotalOutput
    End Select
End Sub

Public Sub computeAndWriteNonRxTotals()
    
End Sub

Public Sub computeAndWriteRxTotals()

End Sub
