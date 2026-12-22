VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RxMedTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements Total

Private pIncludedServices As Scripting.Dictionary
Private pExcludedServices As Scripting.Dictionary

' Keys are "Rx guest name|medication"
Private pUniquePairs As Scripting.Dictionary
Private pAnnuallyUniquePayments As QuarterlyTotal

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    Set pExcludedServices = New Scripting.Dictionary
    Set pUniquePairs = New Scripting.Dictionary
    Set pAnnuallyUniquePayments = New QuarterlyTotal
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As RxTuple
    Set record = tup

    If Not isGBRxRecord(record, addrs) Then Exit Sub

    Dim guestName As Variant
    Dim medication As Variant
    For Each guestName In record.medications.Keys
        For Each medication In record.medications.item(guestName).Keys
            If isEyeRx(CStr(medication)) Then
                pExcludedServices.item(medication) = 1
            Else
                pIncludedServices.item(medication) = 1

                Dim pair As String
                pair = guestName & "|" & medication
                If Not pUniquePairs.exists(pair) Then
                    pUniquePairs.add pair, 1
                    pAnnuallyUniquePayments.increment record.visitDate
                End If
            End If
        Next
    Next
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    Set output.wsheet = RxTotalsSheet

    output.title = "Gaithersburg HELP - City - Medication Totals"
    output.includedLabel = "Rx included: "
    output.excludedLabel = "Rx excluded: "
    addRxToServices output.includedServices, pIncludedServices
    addRxToServices output.excludedServices, pExcludedServices

    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "Annually unique medication payments to GB guest names (# of unique medication-Rx guest name pairs, same name visiting on the same date for two different medications count twice, same address can have multiple Rx guest names)"
    row.addQuarterlyTotal pAnnuallyUniquePayments
    output.totalRows.addRow row

    Set Total_getOutput = output
End Function
