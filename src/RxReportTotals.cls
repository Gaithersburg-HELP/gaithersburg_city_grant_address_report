VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RxReportTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements Total

' Key: guest ID, val: TotalOutputRow
Private pRows As Scripting.Dictionary
' Keys are "guest ID|Rx guest name", each counted once as a household member
Private pIDNames As Scripting.Dictionary

Private Sub Class_Initialize()
    Set pRows = New Scripting.Dictionary
    Set pIDNames = New Scripting.Dictionary
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As RxTuple
    Set record = tup

    If Not isGBRxRecord(record, addrs) Then Exit Sub

    Dim names As Variant
    names = record.medications.Keys

    Dim row As TotalOutputRow
    If pRows.exists(record.Tuple_ID) Then
        Set row = pRows.item(record.Tuple_ID)
    Else
        Set row = New TotalOutputRow
        row.setProgram getProgramStr(RxAsst)

        Dim addr As AddressTuple
        Set addr = addrs.Tuple(record.Tuple_ID)

        row.streetNo = addr.GburgFormatValidAddress.getAddressField(addressKey.streetNum)
        row.streetName = addr.GburgFormatValidAddress.getAddressField(addressKey.PrefixedStreetname)
        row.streetType = addr.GburgFormatValidAddress.getAddressField(addressKey.streetType)
        row.unit = addr.GburgFormatValidAddress.getAddressField(addressKey.unitType)
        row.unitNum = addr.GburgFormatValidAddress.getAddressField(addressKey.unitNum)
        row.city = "Gaithersburg"
        row.state = "MD"
        ' First Rx guest name on the guest's first visit (#1 name, the guest themselves in real data)
        row.initials = getInitials(CStr(names(0)))

        pRows.add record.Tuple_ID, row
    End If

    Dim visit As QuarterlyTotal
    Set visit = New QuarterlyTotal
    visit.increment record.visitDate
    row.addQuarterlyTotal visit

    ' Rx data has no ages: every Rx guest name under the guest ID counts as an adult member
    Dim guestName As Variant
    For Each guestName In names
        Dim idName As String
        idName = record.Tuple_ID & "|" & guestName
        If Not pIDNames.exists(idName) Then
            pIDNames.add idName, 1
            row.numHouseholdMembers = row.numHouseholdMembers + 1
            row.numAdults = row.numHouseholdMembers
        End If
    Next
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    Set output.wsheet = RxReportSheet
    output.includedServices.addStr "All records on pasted RX sheet"
    output.excludedServices.addStr "None"

    Dim id As Variant
    For Each id In pRows.Keys
        output.totalRows.addRow pRows.item(id)
    Next

    Set Total_getOutput = output
End Function
