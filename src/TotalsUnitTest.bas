Attribute VB_Name = "TotalsUnitTest"
'@TestModule
'@Folder("City_Grant_Address_Report.test")
Option Explicit

Private Assert As Rubberduck.AssertClass

'@ModuleInitialize
Private Sub ModuleInitialize()
    Set Assert = CreateObject("Rubberduck.AssertClass")
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
    Set Assert = Nothing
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
    
    CompareSheetCSV Assert, NonRxTotalsSheet.name, ThisWorkbook.path & "\testdata\TotalsUI.csv"
    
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
    totals.addTotalToCol "CountyFoodTotals", col
    
    Dim outputCol As Collection
    Set outputCol = totals.computeNonRxTotals(col, addrs)
    
    MacroEntry NonRxTotalsSheet
    writeOutputCol outputCol
    MacroExit NonRxTotalsSheet
    
    CompareSheetCSV Assert, NonRxTotalsSheet.name, ThisWorkbook.path & "\testdata\Totals_1_Output.csv"
    
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

'@TestMethod
Public Sub testNonRxReportTotals()
    On Error GoTo TestFail
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_6.csv", PasteRecordsSheet
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_6_Addrs.csv", AutocorrectAddrsSheet
    
    Dim addrs As AddressTuples
    Set addrs = addresses.loadAddresses()
    
    Dim col As Collection
    Set col = New Collection
    totals.addTotalToCol "NonRxReportTotals", col
    
    Dim outputCol As Collection
    Set outputCol = totals.computeNonRxTotals(col, addrs)
    
    MacroEntry NonRxReportSheet
    writeOutputCol outputCol
    MacroExit NonRxReportSheet
    
    Assert.AreEqual "Included services: 7, Baby Cereal, Baby food ( Up to 1 Year), Clothes, Doof, Food, Food-Delivery, Milk-based Formula (Up to 1 Year), Soy-based Formula (Up to 15 Months) | Excluded services: Baby Essentials, Rx Asst", getSheetDescriptorRng(NonRxReportSheet).Value, "Description incorrect"
    CompareSheetCSV Assert, NonRxReportSheet.name, ThisWorkbook.path & "\testdata\Totals_6_NonRxReport.csv"
    
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

'@TestMethod
Public Sub testCityInfantTotals()
    On Error GoTo TestFail
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_Infant.csv", PasteRecordsSheet
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_Infant_Addrs.csv", AutocorrectAddrsSheet
    
    Dim addrs As AddressTuples
    Set addrs = addresses.loadAddresses()
    
    Dim col As Collection
    Set col = New Collection
    totals.addTotalToCol "CityInfantTotals", col
    
    Dim outputCol As Collection
    Set outputCol = totals.computeNonRxTotals(col, addrs)
    
    MacroEntry NonRxTotalsSheet
    writeOutputCol outputCol
    MacroExit NonRxTotalsSheet
    
    CompareSheetCSV Assert, NonRxTotalsSheet.name, ThisWorkbook.path & "\testdata\Totals_Infant_Output.csv"
    
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

'@TestMethod
Public Sub testSenecaInfantTotals()
    On Error GoTo TestFail
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_Seneca.csv", PasteRecordsSheet
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_Seneca_Addrs.csv", AutocorrectAddrsSheet
    
    Dim addrs As AddressTuples
    Set addrs = addresses.loadAddresses()
    
    Dim col As Collection
    Set col = New Collection
    totals.addTotalToCol "CitySenecaPantryTotals", col
    totals.addTotalToCol "CitySenecaDeliveryTotals", col
    totals.addTotalToCol "CitySenecaDistTotals", col
    totals.addTotalToCol "CitySenecaFoodTotals", col
    
    Dim outputCol As Collection
    Set outputCol = totals.computeNonRxTotals(col, addrs)
    
    MacroEntry NonRxTotalsSheet
    writeOutputCol outputCol
    MacroExit NonRxTotalsSheet
    
    CompareSheetCSV Assert, NonRxTotalsSheet.name, ThisWorkbook.path & "\testdata\Totals_Seneca_Output.csv"
    
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

'@TestMethod
Public Sub testRxTotals()
    On Error GoTo TestFail
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_Rx.csv", PasteRxSheet
    PasteByMacro ThisWorkbook.path & "\testdata\Totals_Rx_Addrs.csv", AutocorrectAddrsSheet
    
    Dim addrs As AddressTuples
    Set addrs = addresses.loadAddresses()
    
    Dim col As Collection
    Set col = New Collection
    totals.addTotalToCol "RxMedTotals", col
    totals.addTotalToCol "RxExamTotals", col
    totals.addTotalToCol "RxGlassTotals", col
    totals.addTotalToCol "RxAsstTotals", col
    totals.addTotalToCol "RxReportTotals", col

    Dim outputCol As Collection
    Set outputCol = totals.computeRxTotals(col, addrs)
    
    MacroEntry RxTotalsSheet
    writeOutputCol outputCol
    MacroExit RxTotalsSheet
    
    CompareSheetCSV Assert, RxTotalsSheet.name, ThisWorkbook.path & "\testdata\Totals_Rx_Output.csv"
    CompareSheetCSV Assert, RxReportSheet.name, ThisWorkbook.path & "\testdata\Totals_Rx_Report.csv"
    
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub
