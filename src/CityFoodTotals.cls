VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CityFoodTotals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Implements total

Private pIncludedServices As Scripting.Dictionary
Private pExcludedServices As Scripting.Dictionary

Private pGBUniqueIDs As Scripting.Dictionary
Private pGBAnnuallyUniqueResidents As QuarterlyTotal
Private pGBAnnuallyUniqueHouseholds As QuarterlyTotal
Private pGBNonUniqueHouseholds As QuarterlyTotal
Private pPoundsOfFood As QuarterlyTotal

Private Sub Class_Initialize()
    Set pIncludedServices = New Scripting.Dictionary
    pIncludedServices("Food") = 1
    pIncludedServices("Food-Delivery") = 1
    Set pExcludedServices = New Scripting.Dictionary
    Set pGBUniqueIDs = New Scripting.Dictionary
    Set pGBAnnuallyUniqueResidents = New QuarterlyTotal
    Set pGBAnnuallyUniqueHouseholds = New QuarterlyTotal
    Set pGBNonUniqueHouseholds = New QuarterlyTotal
    Set pPoundsOfFood = New QuarterlyTotal
End Sub

Public Sub Total_count(ByVal tup As tuple, ByVal addrs As AddressTuples)
    Dim record As NonRxTuple
    Set record = tup
    
    If Not pIncludedServices.exists(record.service) Then
        If Not pExcludedServices.exists(record.service) Then
            pExcludedServices.add record.service, 1
        End If
        Exit Sub
    End If
    
    If addrs.tuple(record.Tuple_ID).InCity = ValidInCity Then
        If Not pGBUniqueIDs.exists(record.Tuple_ID) Then
            pGBUniqueIDs.add record.Tuple_ID, 1
            pGBAnnuallyUniqueResidents.increment record.visitDate, record.householdTotal
            pGBAnnuallyUniqueHouseholds.increment record.visitDate
        End If
        
        pGBNonUniqueHouseholds.increment (record.visitDate)
    End If
    
    pPoundsOfFood.increment record.visitDate, 8 * record.householdTotal
End Sub

Public Function Total_getOutput() As TotalOutput
    Dim output As TotalOutput
    Set output = New TotalOutput
    
    output.title = "Gaithersburg HELP - City - Food Totals"
    output.includedServices.addArr pIncludedServices.Keys
    output.excludedServices.addArr pExcludedServices.Keys()
    
    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "# of annually unique GB residents (# of unduplicated household members, uniques do NOT reset between quarters)"
    row.addQuarterlyTotal pGBAnnuallyUniqueResidents
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "# of annually unique GB households (# of unduplicated households, uniques do NOT reset between quarters)"
    row.addQuarterlyTotal pGBAnnuallyUniqueHouseholds
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "# of nonunique GB households (# of duplicated households)"
    row.addQuarterlyTotal pGBNonUniqueHouseholds
    output.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "Total GB + Non-GB pounds of food (8*# of duplicated household members, residents + non-residents)"
    row.addQuarterlyTotal pPoundsOfFood
    output.totalRows.addRow row
    
    Set Total_getOutput = output
End Function
