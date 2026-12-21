VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CityInfantTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements Total

Private pIncludedServices As Scripting.Dictionary
Private pExcludedServices As Scripting.Dictionary

Private pUniqueGuestIDs As Scripting.Dictionary
Private pDuplicatedInfants As QuarterlyTotal
Private pUnduplicatedInfants As QuarterlyTotal

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    Set pExcludedServices = New Scripting.Dictionary
    Set pUniqueGuestIDs = New Scripting.Dictionary
    Set pDuplicatedInfants = New QuarterlyTotal
    Set pUnduplicatedInfants = New QuarterlyTotal
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As NonRxTuple
    Set record = tup
    
    If addrs.Tuple(record.Tuple_ID).InCity <> ValidInCity Then
        Exit Sub
    End If
    
    If Not isInfantNeedsService(record.service) Then
        If Not pExcludedServices.exists(record.service) Then
            pExcludedServices.add record.service, 1
        End If
        Exit Sub
    End If
    
    If Not pIncludedServices.exists(record.service) Then
        pIncludedServices.add record.service, 1
    End If
    
    If Not pUniqueGuestIDs.exists(record.Tuple_ID) Then
        pUnduplicatedInfants.increment record.visitDate, record.zeroToOneTotal
        pUniqueGuestIDs.add record.Tuple_ID, 1
    End If
    pDuplicatedInfants.increment record.visitDate, record.zeroToOneTotal
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    output.title = "Gaithersburg HELP - City - Infant Totals"
    output.includedServices.addArr pIncludedServices.Keys
    output.excludedServices.addArr pExcludedServices.Keys

    
    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "# of unduplicated GB infants with baby food/formula services (# of unduplicated infants ages 0-1 with services corresponding to baby food or milk, assuming all infants in the household were served, uniques do NOT reset)"
    row.addQuarterlyTotal pUnduplicatedInfants
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "# of duplicated GB infant visits with baby food or milk services (# of duplicated infants ages 0-1 with services corresponding to baby food or milk, assuming all infants in the household were served)"
    row.addQuarterlyTotal pDuplicatedInfants
    output.totalRows.addRow row
    
    Set Total_getOutput = output
End Function

