VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NonRxReportTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements total

Private pUniqueGuestIDsServices As Scripting.Dictionary ' key: guest ID, val: TotalOutputRow
Private pIncludedServices As Scripting.Dictionary
Private pExcludedServices As Scripting.Dictionary

Private Sub Class_Initialize()
    Set pUniqueGuestIDsServices = New Scripting.Dictionary
    Set pIncludedServices = New Scripting.Dictionary
    Set pExcludedServices = New Scripting.Dictionary
    pExcludedServices.add "Baby Essentials", 1
    pExcludedServices.add "Rx Asst", 1
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As NonRxTuple
    Set record = tup

    If pExcludedServices.exists(record.service) Or _
       addrs.Tuple(record.Tuple_ID).InCity <> InCityCode.ValidInCity Then
        Exit Sub
    End If

    If Not pIncludedServices.exists(record.service) Then
        pIncludedServices.add record.service, 1
    End If
    
    Dim total As QuarterlyTotal
    Set total = New QuarterlyTotal
    total.increment (record.visitDate)

    If pUniqueGuestIDsServices.exists(record.Tuple_ID) Then
        pUniqueGuestIDsServices(record.Tuple_ID).services.addStr record.service
        pUniqueGuestIDsServices(record.Tuple_ID).addQuarterlyTotal total
        pUniqueGuestIDsServices(record.Tuple_ID).setProgram record.service
        Exit Sub
    Else
        Dim row As TotalOutputRow
        Set row = New TotalOutputRow
        
        row.setProgram record.service
        row.services.addStr record.service
        row.addQuarterlyTotal total
        pUniqueGuestIDsServices.add record.Tuple_ID, row

        Dim addr As AddressTuple
        Set addr = addrs.Tuple(record.Tuple_ID)
        
        row.streetNo = addr.GburgFormatValidAddress.getAddressField(addressKey.streetNum)
        row.streetName = addr.GburgFormatValidAddress.getAddressField(addressKey.PrefixedStreetname)
        row.streetType = addr.GburgFormatValidAddress.getAddressField(addressKey.streetType)
        row.unit = addr.GburgFormatValidAddress.getAddressField(addressKey.unitType)
        row.unitNum = addr.GburgFormatValidAddress.getAddressField(addressKey.unitNum)
        row.city = "Gaithersburg"
        row.state = "MD"
        row.initials = record.initials
        row.numHouseholdMembers = record.householdTotal
        row.numAdults = record.eighteenPlusTotal
        row.numChildren = record.zeroToOneTotal + record.oneToSeventeenTotal
    End If
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    Set output.wsheet = NonRxReportSheet
    output.includedServices.addArr pIncludedServices.Keys
    output.excludedServices.addArr pExcludedServices.Keys
    
    Dim id As Variant
    For Each id In pUniqueGuestIDsServices.Keys()
        output.totalRows.addRow pUniqueGuestIDsServices(id)
    Next
    
    Set Total_getOutput = output
End Function
