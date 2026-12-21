VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CountyFoodTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements Total

Private pIncludedServices As Scripting.Dictionary
Private pExcludedServices As Scripting.Dictionary

Private pDuplicatedHouseholds As MonthlyTotal
Private pDuplicatedHouseholds_SizeOne As MonthlyTotal
Private pDuplicatedHouseholds_SizeTwo As MonthlyTotal
Private pDuplicatedHouseholds_SizeThree As MonthlyTotal
Private pDuplicatedHouseholds_SizeFour As MonthlyTotal
Private pDuplicatedHouseholds_SizeFive As MonthlyTotal
Private pDuplicatedHouseholds_SizeSixPlus As MonthlyTotal

Private pDuplicatedHouseholdMembers As MonthlyTotal
Private pPoundsOfFood As MonthlyTotal

Private pUnduplicatedHouseholdMembers As MonthlyTotal
Private pMonthlyUniqueGuestIDs As Scripting.Dictionary ' key: m, val: dictionary whose keys are guest IDs

Private pUnduplicatedHouseholds As MonthlyTotal
Private pUnduplicatedHouseholds_Zipcodes As Scripting.Dictionary 'key: zipcode, val: MonthlyTotals

Private output As TotalOutput

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    pIncludedServices("Food") = 1
    pIncludedServices("Food-Delivery") = 1
    Set pExcludedServices = New Scripting.Dictionary
    
    Set pDuplicatedHouseholds = New MonthlyTotal
    Set pDuplicatedHouseholds_SizeOne = New MonthlyTotal
    Set pDuplicatedHouseholds_SizeTwo = New MonthlyTotal
    Set pDuplicatedHouseholds_SizeThree = New MonthlyTotal
    Set pDuplicatedHouseholds_SizeFour = New MonthlyTotal
    Set pDuplicatedHouseholds_SizeFive = New MonthlyTotal
    Set pDuplicatedHouseholds_SizeSixPlus = New MonthlyTotal
    
    Set pDuplicatedHouseholdMembers = New MonthlyTotal
    Set pPoundsOfFood = New MonthlyTotal
    
    Set pUnduplicatedHouseholdMembers = New MonthlyTotal
    Set pUnduplicatedHouseholds = New MonthlyTotal
    Set pUnduplicatedHouseholds_Zipcodes = New Scripting.Dictionary
    Set pMonthlyUniqueGuestIDs = New Scripting.Dictionary
    
    Dim mon As Long
    For mon = m.jan To m.dec
        pMonthlyUniqueGuestIDs.add mon, New Scripting.Dictionary
    Next
    
    Set output = New TotalOutput
End Sub

Public Sub Total_count(ByVal tup As Tuple, ByVal addrs As AddressTuples)
    Dim record As NonRxTuple
    Set record = tup
    
    If Not pIncludedServices.exists(record.service) Then
        If Not pExcludedServices.exists(record.service) Then
            pExcludedServices.add record.service, 1
        End If
        Exit Sub
    End If

    pDuplicatedHouseholds.increment record.visitDate
    Select Case record.householdTotal
        Case 1
            pDuplicatedHouseholds_SizeOne.increment record.visitDate
        Case 2
            pDuplicatedHouseholds_SizeTwo.increment record.visitDate
        Case 3
            pDuplicatedHouseholds_SizeThree.increment record.visitDate
        Case 4
            pDuplicatedHouseholds_SizeFour.increment record.visitDate
        Case 5
            pDuplicatedHouseholds_SizeFive.increment record.visitDate
        Case Else
            pDuplicatedHouseholds_SizeSixPlus.increment record.visitDate
    End Select
    
    pDuplicatedHouseholdMembers.increment record.visitDate, record.householdTotal
    pPoundsOfFood.increment record.visitDate, 8 * record.householdTotal
    
    If Not pMonthlyUniqueGuestIDs.item(month(record.visitDate)).exists(record.Tuple_ID) Then
        pMonthlyUniqueGuestIDs.item(month(record.visitDate)).add record.Tuple_ID, 1
        pUnduplicatedHouseholdMembers.increment record.visitDate, record.householdTotal
        pUnduplicatedHouseholds.increment record.visitDate
        
        Dim zip As String
        zip = addrs.Tuple(record.Tuple_ID).zipcode()
        If Not pUnduplicatedHouseholds_Zipcodes.exists(zip) Then
            pUnduplicatedHouseholds_Zipcodes.add zip, New MonthlyTotal
        End If
        pUnduplicatedHouseholds_Zipcodes.item(zip).increment record.visitDate
    End If
    
End Sub

Public Function Total_getOutput() As TotalOutput
    output.title = "Gaithersburg HELP - County - Food Totals"
 
    output.includedServices.addArr pIncludedServices.Keys
    output.excludedServices.addArr pExcludedServices.Keys
    
    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "All sizes - Duplicated households (# of guest IDs including multiple visits and services)"
    row.addMonthlyTotal pDuplicatedHouseholds
    output.totalRows.addRow row

    Set row = New TotalOutputRow
    row.title = "1-person size - Duplicated households (# of guest IDs with household size of 1, including multiple visits and services)"
    row.addMonthlyTotal pDuplicatedHouseholds_SizeOne
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "2-person size - Duplicated households (# of guest IDs with household size of 2, including multiple visits and services)"
    row.addMonthlyTotal pDuplicatedHouseholds_SizeTwo
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "3-person size - Duplicated households (# of guest IDs with household size of 3, including multiple visits and services)"
    row.addMonthlyTotal pDuplicatedHouseholds_SizeThree
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "4-person size - Duplicated households (# of guest IDs with household size of 4, including multiple visits and services)"
    row.addMonthlyTotal pDuplicatedHouseholds_SizeFour
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "5-person size - Duplicated households (# of guest IDs with household size of 5, including multiple visits and services)"
    row.addMonthlyTotal pDuplicatedHouseholds_SizeFive
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "6+ person size - Duplicated households (# of guest IDs with household size of 6+, including multiple visits and services)"
    row.addMonthlyTotal pDuplicatedHouseholds_SizeSixPlus
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "Duplicated individuals (# of members in all households, including multiple visits and services)"
    row.addMonthlyTotal pDuplicatedHouseholdMembers
    output.totalRows.addRow row
 
    Set row = New TotalOutputRow
    row.title = "Pounds of food given (8*Duplicated individuals, same as GB + Non-GB pounds of food)"
    row.addMonthlyTotal pPoundsOfFood
    output.totalRows.addRow row
 
    Set row = New TotalOutputRow
    row.title = "Unduplicated individuals (# of household members, counted once per unique guest ID, uniques reset each month)"
    row.addMonthlyTotal pUnduplicatedHouseholdMembers
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "All zipcodes: Unduplicated households (# of households/unique guest IDs, uniques reset each month)"
    row.addMonthlyTotal pUnduplicatedHouseholds
    output.totalRows.addRow row
    
    Dim zipcodes() As Variant
    zipcodes = sortArr(pUnduplicatedHouseholds_Zipcodes.Keys)
    
    Dim zip As Variant
    For Each zip In zipcodes
        Set row = New TotalOutputRow
        row.title = CStr(zip) & ": Unduplicated households (# of households/unique guest IDs, uniques reset each month)"
        row.addMonthlyTotal pUnduplicatedHouseholds_Zipcodes.item(zip)
        output.totalRows.addRow row
    Next
    
    Set Total_getOutput = output
End Function
