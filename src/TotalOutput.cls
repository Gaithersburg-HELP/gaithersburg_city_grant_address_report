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
' Written before the included and excluded lists on the totals sheet
Public includedLabel As String
Public excludedLabel As String
Public totalRows As TotalOutputRows
Public wsheet As Worksheet

Private Sub Class_Initialize()
    Set includedServices = New UniqueStringCol
    Set excludedServices = New UniqueStringCol
    includedLabel = "Services included: "
    excludedLabel = "Services excluded: "
    Set totalRows = New TotalOutputRows
    Set wsheet = NonRxTotalsSheet
End Sub

Private Sub writeTotalsSheet()
    Dim rng As Range
    Set rng = getBlankRow(wsheet.Name)
     
    rng.Cells(1, 1) = "-"
    rng.Offset(1, 0).Cells(1, 1).Value = title
    rng.Offset(2, 0).Cells(1, 1).Value = fitCell(includedLabel & includedServices.buildList())
    rng.Offset(3, 0).Cells(1, 1).Value = fitCell(excludedLabel & excludedServices.buildList())
     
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

Private Sub writeReportRow(ByVal program As String, ByVal row As TotalOutputRow)
    Dim rng As Range
    Set rng = getBlankRow(wsheet.Name)
    rng.Cells(1, 1).Value = program
    rng.Cells(1, getReportStNoCol()).Value = row.streetNo
    rng.Cells(1, getReportStNameCol()).Value = row.streetName
    rng.Cells(1, getReportStTypeCol()).Value = row.streetType
    rng.Cells(1, 5).Value = row.unit
    rng.Cells(1, getReportAptNoCol()).Value = row.unitNum
    rng.Cells(1, 7).Value = row.city
    rng.Cells(1, 8).Value = row.state
    rng.Cells(1, 9).Value = row.initials
    rng.Cells(1, 10).Value = row.numHouseholdMembers
    rng.Cells(1, 11).Value = row.numAdults
    rng.Cells(1, 12).Value = row.numChildren
    If row.q1 > 0 Then
        rng.Cells(1, 13).Value = "x"
    End If
    If row.q2 > 0 Then
        rng.Cells(1, 14).Value = "x"
    End If
    
    If row.q3 > 0 Then
        rng.Cells(1, 15).Value = "x"
    End If
    If row.q4 > 0 Then
        rng.Cells(1, 16).Value = "x"
    End If
    rng.Cells(1, 17).Value = fitCell(row.services.buildList())

End Sub

Private Sub writeReportSheet()
    getSheetDescriptorRng(wsheet).Value = fitCell("Included services: " & includedServices.buildList() & " | Excluded services: " & excludedServices.buildList())
     
    Dim i As Long
    i = 0
    Dim row As TotalOutputRow
    For Each row In totalRows.rows()
        If row.program = Both Then
            writeReportRow getProgramStr(Food), row
            writeReportRow getProgramStr(InfantNeeds), row
        Else
            writeReportRow getProgramStr(row.program), row
        End If
            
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

'@Description("Cuts str to fit in a cell, Excel cells hold at most 32767 characters. Cut strings end with ""...""")
Private Function fitCell(ByVal str As String) As String
    Const MAX_CELL_CHARS As Long = 32767
    Const CUT_MARKER As String = "..."
    If Len(str) > MAX_CELL_CHARS Then
        fitCell = Left$(str, MAX_CELL_CHARS - Len(CUT_MARKER)) & CUT_MARKER
    Else
        fitCell = str
    End If
End Function

Private Sub writeTotalCell(ByVal rng As Range, ByVal val As Double)
    If (val <> getDefaultLongVal()) Then
        rng.Cells(1, 1).Value = val
    End If
End Sub
