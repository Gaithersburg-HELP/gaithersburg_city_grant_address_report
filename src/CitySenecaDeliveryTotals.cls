VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CitySenecaDeliveryTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements total

Private pIncludedServices As Scripting.Dictionary
Private pExcludedServices As Scripting.Dictionary

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    Set pExcludedServices = New Scripting.Dictionary
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
'    Dim record As NonRxTuple
'    Set record = tup
'
'    If Not pIncludedServices.exists(record.service) Then
'        If Not pExcludedServices.exists(record.service) Then
'            pExcludedServices.add record.service, 1
'        End If
'        Exit Sub
'    End If

End Sub

Public Function Total_getOutput() As TotalOutput
    'isReport = true
'
    Dim output As TotalOutput
    Set output = New TotalOutput
'    output.title = "Gaithersburg HELP - County - Food Totals"
'
'    output.includedServices.addArr pIncludedServices.Keys
'    output.excludedServices.addArr pExcludedServices.Keys
'
'    Dim row As TotalOutputRow
'    Set row = New TotalOutputRow
'    row.title = "All sizes - Duplicated households (# of guest IDs including multiple visits and services)"
'    'row.addMonthlyTotal pDuplicatedHouseholds
'    output.totalRows.addRow row
    Set Total_getOutput = output
End Function
