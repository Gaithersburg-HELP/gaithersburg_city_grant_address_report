Attribute VB_Name = "RxTotalsIntegrationTest"
'@IgnoreModule FunctionReturnValueDiscarded
'@TestModule
'@Folder("City_Grant_Address_Report.test")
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
Public Sub TestPasteMultipleRx()
    On Error GoTo TestFail
    
    PasteByMacro ThisWorkbook.path & "\testdata\RxPasteMultiple_Addrs.csv", AutocorrectAddrsSheet
    
    Fakes.MsgBox.Returns vbYes
    Dim wbook As Workbook
    Set wbook = CopyTestRecords(ThisWorkbook.path & "\testdata\RxPasteMultiple.csv")
    userClicks "PasteAndTotalRxRecords"
    wbook.Close
    
    Set wbook = CopyTestRecords(ThisWorkbook.path & "\testdata\RxPasteMultiple.csv")
    userClicks "PasteAndTotalRxRecords"
    wbook.Close
    
    Fakes.MsgBox.Verify.Exactly 2
    CompareSheetCSV Assert, PasteRxSheet.name, ThisWorkbook.path & "\testdata\RxPasteMultiple_Pasted.csv"
 
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub


