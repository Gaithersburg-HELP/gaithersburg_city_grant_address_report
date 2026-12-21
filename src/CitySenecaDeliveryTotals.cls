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

Private pUniqueGuestIDs As Scripting.Dictionary
Private pUnduplicatedHouseholdsDelivery As QuarterlyTotal
Private pDuplicatedHouseholdsDelivery As QuarterlyTotal

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    Set pExcludedServices = New Scripting.Dictionary
    Set pUniqueGuestIDs = New Scripting.Dictionary
    Set pUnduplicatedHouseholdsDelivery = New QuarterlyTotal
    Set pDuplicatedHouseholdsDelivery = New QuarterlyTotal
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As NonRxTuple
    Set record = tup
    
    If addrs.Tuple(record.Tuple_ID).InCity <> ValidInCity Then
        Exit Sub
    End If

    If Not (InStr(1, record.service, "delivery", vbTextCompare) > 0) Then
        If Not pExcludedServices.exists(record.service) Then
            pExcludedServices.add record.service, 1
        End If
        Exit Sub
    End If

    If Not pIncludedServices.exists(record.service) Then
        pIncludedServices.add record.service, 1
    End If
    
    If Not pUniqueGuestIDs.exists(record.Tuple_ID) Then
        pUniqueGuestIDs.add record.Tuple_ID, 1
        pUnduplicatedHouseholdsDelivery.increment record.visitDate
    End If

    pDuplicatedHouseholdsDelivery.increment record.visitDate
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    output.title = "Hope Center - City - Delivery Totals"
    output.includedServices.addArr pIncludedServices.Keys
    output.excludedServices.addArr pExcludedServices.Keys
    
    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "Delivery - # of unduplicated GB households (# of unique guest IDs in GB served by delivery, uniques do NOT reset across quarters)"
    row.addQuarterlyTotal pUnduplicatedHouseholdsDelivery
    output.totalRows.addRow row

    Set row = New TotalOutputRow
    row.title = "Delivery - # of duplicated GB households (# of guest IDs in GB served by delivery, across all visits)"
    row.addQuarterlyTotal pDuplicatedHouseholdsDelivery
    output.totalRows.addRow row

    Set Total_getOutput = output
End Function
