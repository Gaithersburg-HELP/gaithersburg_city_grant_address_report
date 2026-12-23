Attribute VB_Name = "ImportIntegrationTest"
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
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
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
Public Sub TestImportV3()
    On Error GoTo TestFail
    PasteByMacro ThisWorkbook.path & "\testdata\Verify_AllInGburg.csv", PasteRecordsSheet

    
    Fakes.MsgBox.Returns vbYes
    userClicks "ImportRecords", ThisWorkbook.path & "\testdata\Import_3.17.xlsm"
    
    Fakes.MsgBox.Verify.Once
    CompareSheetCSV Assert, AutocorrectAddrsSheet.name, ThisWorkbook.path & "\testdata\Import_3.17_Imported.csv"
 
    userClicks "VerifyAddressesAndTotal"
 
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub

'@TestMethod
Public Sub TestImportV4()
    On Error GoTo TestFail
    PasteByMacro ThisWorkbook.path & "\testdata\Verify_AllInGburg.csv", PasteRecordsSheet
    
    Fakes.MsgBox.Returns vbYes
    userClicks "ImportRecords", ThisWorkbook.path & "\testdata\Import_4.xlsm"
    
    Fakes.MsgBox.Verify.Once
    CompareSheetCSV Assert, AutocorrectAddrsSheet.name, ThisWorkbook.path & "\testdata\Import_4_Imported.csv"
 
    userClicks "VerifyAddressesAndTotal"
 
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub
