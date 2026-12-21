VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CitySenecaPantryTotals"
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
Private pUnduplicatedHouseholds As QuarterlyTotal
Private pDuplicatedHouseholds As QuarterlyTotal

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    Set pExcludedServices = New Scripting.Dictionary
    Set pUniqueGuestIDs = New Scripting.Dictionary
    Set pUnduplicatedHouseholds = New QuarterlyTotal
    Set pDuplicatedHouseholds = New QuarterlyTotal
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As NonRxTuple
    Set record = tup
    
    If addrs.Tuple(record.Tuple_ID).InCity <> ValidInCity Then
        Exit Sub
    End If

    If Not (InStr(1, record.service, "Choice Pantry", vbTextCompare) > 0) And _
       Not (InStr(1, record.service, "Courtesy Bag", vbTextCompare) > 0) Then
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
        pUnduplicatedHouseholds.increment record.visitDate
    End If

    pDuplicatedHouseholds.increment record.visitDate
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    output.title = "Hope Center - City - Pantry Totals"
    output.includedServices.addArr pIncludedServices.Keys
    output.excludedServices.addArr pExcludedServices.Keys
    
    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "Pantry - # of unduplicated GB households (# of unique guest IDs in GB served by pantry, uniques do NOT reset across quarters)"
    row.addQuarterlyTotal pUnduplicatedHouseholds
    output.totalRows.addRow row

    Set row = New TotalOutputRow
    row.title = "Pantry - # of duplicated GB households (# of guest IDs in GB served by pantry, across all visits)"
    row.addQuarterlyTotal pDuplicatedHouseholds
    output.totalRows.addRow row

    Set Total_getOutput = output
End Function
