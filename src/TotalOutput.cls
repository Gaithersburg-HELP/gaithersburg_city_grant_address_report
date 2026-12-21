VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TotalOutput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Public title As String
Public includedServices As UniqueStringCol
Public excludedServices As UniqueStringCol
Public totalRows As TotalOutputRows
Public wsheet As Worksheet

Private Sub Class_Initialize()
    Set includedServices = New UniqueStringCol
    Set excludedServices = New UniqueStringCol
    Set totalRows = New TotalOutputRows
    Set wsheet = NonRxTotalsSheet
End Sub

Private Sub writeTotalsSheet()
    Dim rng As Range
    Set rng = getBlankRow(wsheet.Name)
     
    rng.Cells(1, 1) = "-"
    rng.Offset(1, 0).Cells(1, 1).Value = title
    rng.Offset(2, 0).Cells(1, 1).Value = "Services included: " & includedServices.buildList()
    rng.Offset(3, 0).Cells(1, 1).Value = "Services excluded: " & excludedServices.buildList()
     
    Dim i As Long
    i = 0
    Dim row As TotalOutputRow
    For Each row In totalRows.rows()
        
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

Private Sub writeReportSheet()
    getSheetDescriptorRng(wsheet).Value = "Included services: " & includedServices.buildList() & " | Excluded services: " & excludedServices.buildList()
    
    Dim rng As Range
    Set rng = getBlankRow(wsheet.Name)
    
    Dim i As Long
    i = 0
    Dim row As TotalOutputRow
    For Each row In totalRows.rows()
        rng.Offset(i, 0).Cells(1, 1).Value = "Food"
        rng.Offset(i, 0).Cells(1, getReportStNoCol()).Value = row.streetNo
        rng.Offset(i, 0).Cells(1, getReportStNameCol()).Value = row.streetName
        rng.Offset(i, 0).Cells(1, getReportStTypeCol()).Value = row.streetType
        rng.Offset(i, 0).Cells(1, 5).Value = row.unit
        rng.Offset(i, 0).Cells(1, getReportAptNoCol()).Value = row.unitNum
        rng.Offset(i, 0).Cells(1, 7).Value = row.city
        rng.Offset(i, 0).Cells(1, 8).Value = row.state
        rng.Offset(i, 0).Cells(1, 9).Value = row.initials
        rng.Offset(i, 0).Cells(1, 10).Value = row.numHouseholdMembers
        rng.Offset(i, 0).Cells(1, 11).Value = row.numAdults
        rng.Offset(i, 0).Cells(1, 12).Value = row.numChildren
        If row.q1 > 0 Then
            rng.Offset(i, 0).Cells(1, 13).Value = "x"
        End If
        If row.q2 > 0 Then
            rng.Offset(i, 0).Cells(1, 14).Value = "x"
        End If
        If row.q3 > 0 Then
            rng.Offset(i, 0).Cells(1, 15).Value = "x"
        End If
        If row.q4 > 0 Then
            rng.Offset(i, 0).Cells(1, 16).Value = "x"
        End If
        rng.Offset(i, 0).Cells(1, 17).Value = row.services.buildList()
        
        i = i + 1
    Next
End Sub

Public Sub writeOutput()
    Select Case wsheet.Name
        Case NonRxTotalsSheet.Name, RxTotalsSheet.Name
            writeTotalsSheet
        Case NonRxReportSheet.Name, RxReportSheet.Name
            writeReportSheet
    End Select
End Sub

Private Sub writeTotalCell(ByVal rng As Range, ByVal val As Long)
    If (val <> getDefaultLongVal()) Then
        rng.Cells(1, 1).Value = val
    End If
End Sub
