VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RxGlassTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements Total

Private pIncludedServices As Scripting.Dictionary
Private pExcludedServices As Scripting.Dictionary

' Keys are Rx guest names given eyeglasses
Private pUniqueNames As Scripting.Dictionary
Private pAnnualUniques As QuarterlyTotal

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    Set pExcludedServices = New Scripting.Dictionary
    Set pUniqueNames = New Scripting.Dictionary
    Set pAnnualUniques = New QuarterlyTotal
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As RxTuple
    Set record = tup

    If Not isGBRxRecord(record, addrs) Then Exit Sub

    Dim guestName As Variant
    Dim medication As Variant
    For Each guestName In record.medications.Keys
        For Each medication In record.medications.item(guestName).Keys
            If medication = EYEGLASSES_RX Then
                pIncludedServices.item(medication) = 1
                If Not pUniqueNames.exists(guestName) Then
                    pUniqueNames.add guestName, 1
                    pAnnualUniques.increment record.visitDate
                End If
            Else
                pExcludedServices.item(medication) = 1
            End If
        Next
    Next
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    Set output.wsheet = RxTotalsSheet

    output.title = "Gaithersburg HELP - City - Eyeglass Totals"
    output.includedLabel = "Rx included: "
    output.excludedLabel = "Rx excluded: "
    addRxToServices output.includedServices, pIncludedServices
    addRxToServices output.excludedServices, pExcludedServices

    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "Eyeglasses - # of unduplicated GB Rx guest names (same address can count for multiple guest names)"
    row.addQuarterlyTotal pAnnualUniques
    output.totalRows.addRow row

    Set Total_getOutput = output
End Function
