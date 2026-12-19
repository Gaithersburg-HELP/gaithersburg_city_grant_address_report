Attribute VB_Name = "TotalsUnitTest"
'@TestModule
'@Folder("City_Grant_Address_Report.test")
Option Explicit

Private Assert As Rubberduck.AssertClass

'@ModuleInitialize
Private Sub ModuleInitialize()
    Set Assert = CreateObject("Rubberduck.AssertClass")
End Sub

'@TestInitialize
Private Sub TestInitialize()
    SheetUtilities.TestSetupCleanup
End Sub

'@TestCleanup
Private Sub TestCleanup()
    SheetUtilities.TestSetupCleanup
End Sub

'@TestMethod
Public Sub TestTotalsUI()
    On Error GoTo TestFail
    
    Dim cityNonRxTotals As TotalOutput
    Set cityNonRxTotals = New TotalOutput
    
    cityNonRxTotals.title = "Gaithersburg HELP - City - Food Totals"
    cityNonRxTotals.includedServices.addStr ("Food")
    cityNonRxTotals.includedServices.addStr ("Food-Delivery")
    cityNonRxTotals.excludedServices.addStr ("Baby Food - Cereal")
    cityNonRxTotals.excludedServices.addStr ("Formula")
    
    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    row.title = "# of annually unique GB residents (# of unduplicated household members, uniques do NOT reset between quarters)"
    row.q1 = 1
    row.q2 = 2
    row.q3 = 3
    row.q4 = 4
    row.annual = 10
    cityNonRxTotals.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "# of annually unique GB households (# of unduplicated households, uniques do NOT reset between quarters)"
    row.q1 = 4
    row.q2 = 3
    row.q3 = 2
    row.q4 = 1
    row.annual = 10
    cityNonRxTotals.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "# of nonunique GB households (# of duplicated households)"
    cityNonRxTotals.totalRows.addRow row
    
    Dim countyNonRxTotals As TotalOutput
    Set countyNonRxTotals = New TotalOutput
    
    countyNonRxTotals.title = "Gaithersburg HELP - County - Food Totals"
    countyNonRxTotals.includedServices.addStr ("Food")
    countyNonRxTotals.includedServices.addStr ("food-delivery")
    countyNonRxTotals.excludedServices.addStr ("Baby Food - Cereal")
    countyNonRxTotals.excludedServices.addStr ("Formula")
    
    Set row = New TotalOutputRow
    row.title = "Duplicated households (# of Guest IDs, incl. multiple visits and services)"
    row.q1 = 5
    row.q2 = 6
    row.q3 = 7
    row.q4 = 8
    row.annual = 9
    row.jul = 7
    row.aug = 8
    row.sep = 9
    row.oct = 10
    row.nov = 11
    row.dec = 12
    row.jan = 1
    row.feb = 2
    row.mar = 3
    row.apr = 4
    row.may = 5
    row.jun = 6
    countyNonRxTotals.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "1-person households: Duplicated (# of Guest IDs, incl. multiple visits and services, with one person households)"
    row.q1 = 0
    row.q3 = 0
    row.annual = 0
    row.jul = 0
    row.sep = 0
    row.nov = 0
    row.jan = 0
    row.mar = 0
    row.may = 0
    row.jun = 0
    countyNonRxTotals.totalRows.addRow row
    
    Set row = New TotalOutputRow
    row.title = "6+ person households: Duplicated (# of Guest IDs, incl. multiple visits and services, with six person households)"
    countyNonRxTotals.totalRows.addRow row
    
    MacroEntry NonRxTotalsSheet
    cityNonRxTotals.writeOutput
    countyNonRxTotals.writeOutput
    MacroExit NonRxTotalsSheet
    
    CompareSheetCSV Assert, NonRxTotalsSheet.Name, ThisWorkbook.path & "\testdata\TotalsUI.csv"
    
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

'@TestMethod
Public Sub testGburgHELPFoodTotals()
    On Error GoTo TestFail
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_1.csv", PasteRecordsSheet
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_1_Addrs.csv", AutocorrectAddrsSheet, False
    
    Dim addrs As AddressTuples
    Set addrs = addresses.loadAddresses()
    
    Dim col As Collection
    Set col = New Collection
    totals.addTotalToCol "CityFoodTotals", col
    
    Dim outputCol As Collection
    Set outputCol = totals.computeNonRxTotals(col, addrs)
    
    Dim output As TotalOutput
    Set output = outputCol.item(1)
    
    Assert.AreEqual "Gaithersburg HELP - City - Food Totals", output.title, "Title incorrect"
    Assert.AreEqual "Food, Food-Delivery", output.includedServices.buildList(), "Included services incorrect"
    Assert.AreEqual "Rx Asst", output.excludedServices.buildList(), "Excluded services incorrect"
    Assert.AreEqual "# of annually unique GB residents (# of unduplicated household members, uniques do NOT reset between quarters)", output.totalRows.row(1).title, "Title incorrect"
    Assert.AreEqual 8&, output.totalRows.row(1).q1, "Q1 incorrect"
    Assert.AreEqual 10&, output.totalRows.row(1).q2, "Q2 incorrect"
    Assert.AreEqual 16&, output.totalRows.row(1).q3, "Q3 incorrect"
    Assert.AreEqual 23&, output.totalRows.row(1).q4, "Q4 incorrect"
    Assert.AreEqual 57&, output.totalRows.row(1).annual, "Annual incorrect"
    Assert.AreEqual "# of annually unique GB households (# of unduplicated households, uniques do NOT reset between quarters)", output.totalRows.row(2).title, "Title incorrect"
    Assert.AreEqual 1&, output.totalRows.row(2).q1, "Q1 incorrect"
    Assert.AreEqual 2&, output.totalRows.row(2).q2, "Q2 incorrect"
    Assert.AreEqual 5&, output.totalRows.row(2).q3, "Q3 incorrect"
    Assert.AreEqual 4&, output.totalRows.row(2).q4, "Q4 incorrect"
    Assert.AreEqual 12&, output.totalRows.row(2).annual, "Annual incorrect"
    Assert.AreEqual "# of nonunique GB households (# of duplicated households)", output.totalRows.row(3).title, "Title incorrect"
    Assert.AreEqual 2&, output.totalRows.row(3).q1, "Q1 incorrect"
    Assert.AreEqual 2&, output.totalRows.row(3).q2, "Q2 incorrect"
    Assert.AreEqual 7&, output.totalRows.row(3).q3, "Q3 incorrect"
    Assert.AreEqual 4&, output.totalRows.row(3).q4, "Q4 incorrect"
    Assert.AreEqual 15&, output.totalRows.row(3).annual, "Annual incorrect"
    Assert.AreEqual "Total GB + Non-GB pounds of food (8*# of duplicated household members, residents + non-residents)", output.totalRows.row(4).title, "Title incorrect"
    Assert.AreEqual 232&, output.totalRows.row(4).q1, "Q1 incorrect"
    Assert.AreEqual 120&, output.totalRows.row(4).q2, "Q2 incorrect"
    Assert.AreEqual 312&, output.totalRows.row(4).q3, "Q3 incorrect"
    Assert.AreEqual 224&, output.totalRows.row(4).q4, "Q4 incorrect"
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

'@TestMethod
Public Sub testTotals_2()
    On Error GoTo TestFail
    CompareSheetCSV Assert, NonRxTotalsSheet.Name, ThisWorkbook.path & "\testdata\TotalsUI.csv"
    
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub
