VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RxAsstTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements Total

' Guest IDs not in the address database, without a finished address, or without Rx data
Private pCheckIDs As Scripting.Dictionary

' Keys are Rx guest names
Private pUniqueNames As Scripting.Dictionary
' Keys are "Rx guest name|visit date"
Private pUniqueVisits As Scripting.Dictionary

Private pAnnualUniques As QuarterlyTotal
Private pVisits As QuarterlyTotal
Private pExpenditure As QuarterlyTotal

Private Sub Class_Initialize()
    Set pCheckIDs = New Scripting.Dictionary
    Set pUniqueNames = New Scripting.Dictionary
    Set pUniqueVisits = New Scripting.Dictionary
    Set pAnnualUniques = New QuarterlyTotal
    Set pVisits = New QuarterlyTotal
    Set pExpenditure = New QuarterlyTotal
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As RxTuple
    Set record = tup

    If Not isGBRxRecord(record, addrs) Then
        ' Not counted: flag it only if its address or Rx data is missing
        If Not isValidRxRecord(record, addrs) Then pCheckIDs.item(record.Tuple_ID) = 1
        Exit Sub
    End If

    ' Use the visit's total Rx cost, not the sum of each medication's cost
    pExpenditure.increment record.visitDate, record.totalCost

    Dim guestName As Variant
    For Each guestName In record.medications.Keys
        If Not pUniqueNames.exists(guestName) Then
            pUniqueNames.add guestName, 1
            pAnnualUniques.increment record.visitDate
        End If

        Dim visit As String
        visit = guestName & "|" & Format$(record.visitDate, "yyyy-mm-dd")
        If Not pUniqueVisits.exists(visit) Then
            pUniqueVisits.add visit, 1
            pVisits.increment record.visitDate
        End If
    Next
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    Set output.wsheet = RxTotalsSheet

    output.title = "Gaithersburg HELP - City - Rx Asst Totals"
    output.includedLabel = "Rx included: "
    output.includedServices.addStr "all"
    output.excludedLabel = "CHECK these IDs for missing address/rx data (excluded from totals): "
    output.excludedServices.addArr pCheckIDs.Keys

    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "# of GB residents given Rx Asst (# of unduplicated Rx guest names)"
    row.addQuarterlyTotal pAnnualUniques
    output.totalRows.addRow row

    Set row = New TotalOutputRow
    row.title = "# of GB resident visits (same guest name increases count for each unique visit date they visited)"
    row.addQuarterlyTotal pVisits
    output.totalRows.addRow row

    Set row = New TotalOutputRow
    row.title = "GB resident expenditure total"
    row.addQuarterlyTotal pExpenditure
    output.totalRows.addRow row

    Set Total_getOutput = output
End Function
