Attribute VB_Name = "NonRxTotalsIntegrationTest"
'@IgnoreModule FunctionReturnValueDiscarded
'@TestModule
'@Folder "City_Grant_Address_Report.test"
Option Explicit

Option Private Module

Private Assert As Object
Private Fakes As Object

'@ModuleInitialize
Private Sub ModuleInitialize()
    'this method runs once per module.
    Set Assert = CreateObject("Rubberduck.AssertClass")
    Set Fakes = CreateObject("Rubberduck.FakesProvider")
    
    getAPIKeyRng.Value = Split(getCSV(LibFileTools.GetLocalPath(ThisWorkbook.path) & "\apikeys.csv")(0), ",")(1)
    
    ' ScreenUpdating, Visible result in buggy behavior, don't turn on
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
    'this method runs once per module.
    Set Assert = Nothing
    Set Fakes = Nothing
    
    getAPIKeyRng.Value = vbNullString
    
    MacroExit PasteRecordsSheet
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
Public Sub TestPasteMultiple()
    On Error GoTo TestFail
    
    Fakes.MsgBox.Returns vbYes
    Dim wbook As Workbook
    Set wbook = CopyTestRecords(ThisWorkbook.path & "\testdata\NonRxPasteMultiple_AllInGburg.csv")
    userClicks "PasteAndTotalRecords"
    wbook.Close
    
    Set wbook = CopyTestRecords(ThisWorkbook.path & "\testdata\NonRxPasteMultiple_AllInGburg.csv")
    userClicks "PasteAndTotalRecords"
    wbook.Close
    
    Fakes.MsgBox.Verify.Exactly 2
    CompareSheetCSV Assert, PasteRecordsSheet.name, ThisWorkbook.path & "\testdata\NonRxPasteMultiple_AllInGburg_Pasted.csv"
    CompareSheetCSV Assert, AutocorrectAddrsSheet.name, ThisWorkbook.path & "\testdata\NonRxPasteMultiple_AllInGburg_Addrs.csv"
 
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

'@TestMethod
Public Sub TestVerify()
    On Error GoTo TestFail
    PasteByMacro ThisWorkbook.path & "\testdata\Verify_AllInGburg.csv", PasteRecordsSheet
    PasteByMacro ThisWorkbook.path & "\testdata\Verify_AllInGburg_Addrs.csv", AutocorrectAddrsSheet, False
    
    Fakes.MsgBox.Returns vbYes
    userClicks "VerifyAddressesAndTotal"
    
    Fakes.MsgBox.Verify.Exactly 1
    CompareSheetCSV Assert, AutocorrectAddrsSheet.name, ThisWorkbook.path & "\testdata\Verify_AllInGburg_Output.csv"
 
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

