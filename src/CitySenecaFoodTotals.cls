VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CitySenecaFoodTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements Total

Private pIncludedServices As Scripting.Dictionary
Private pExcludedServices As Scripting.Dictionary
Private pFoodPounds As QuarterlyTotal

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    Set pExcludedServices = New Scripting.Dictionary
    Set pFoodPounds = New QuarterlyTotal
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As NonRxTuple
    Set record = tup

    If addrs.Tuple(record.Tuple_ID).InCity <> ValidInCity Then
        Exit Sub
    End If

    If InStr(1, record.service, "baby essentials", vbTextCompare) > 0 Then
        pExcludedServices.add record.service, 1
        Exit Sub
    End If
    
    If Not pIncludedServices.exists(record.service) Then
        pIncludedServices.add record.service, 1
    End If

    pFoodPounds.increment record.visitDate, 8 * record.householdTotal
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    output.title = "Hope Center - City - Pounds of Food Totals"

    output.includedServices.addArr pIncludedServices.Keys
    output.excludedServices.addArr pExcludedServices.Keys
    
    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "Estimated pounds of food served to GB residents (8 * # of duplicated household members across all visits)"
    row.addQuarterlyTotal pFoodPounds
    output.totalRows.addRow row
    
    Set Total_getOutput = output
End Function
