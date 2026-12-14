Attribute VB_Name = "RecordsIntegrationTest"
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
    
    MacroExit PasteAddrsSheet
End Sub

'@TestInitialize
Private Sub TestInitialize()
    SheetUtilities.TestSetupCleanup
End Sub

'@TestCleanup
Private Sub TestCleanup()
    SheetUtilities.TestSetupCleanup
End Sub

Private Sub PasteTestRecords(ByVal csvPath As String, ByVal pasteFn As String)
    Dim bookToCopy As Workbook
    Set bookToCopy = Workbooks.Open(csvPath)
    Dim rngToCopy As Range
    Set rngToCopy = bookToCopy.Sheets.[_Default](1).UsedRange.Offset(1, 0)
    
    ' Skip header row and last test notes column
    Set rngToCopy = rngToCopy.Resize(rngToCopy.Rows.Count - 1, rngToCopy.Columns.Count - 1)
    rngToCopy.Copy
    
    ThisWorkbook.Activate
    Application.Run (pasteFn)
    
    setClipboardToBlankLine
    
    bookToCopy.Close
End Sub

Public Sub PasteAddrsTestRecords(ByVal csvPath As String)
    PasteTestRecords csvPath, "InterfaceButtons.PasteAddAddrsRecords"
End Sub

Public Sub OutputTestFail(ByVal Assert As Object)
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
End Sub

'@TestMethod
Public Sub TestAllAddresses()
    On Error GoTo TestFail
       
    MacroEntry PasteAddrsSheet
    PasteAddrsTestRecords ThisWorkbook.path & "\testdata\AllAddresses_1.csv"
    CompareSheetCSV Assert, AutocorrectAddrsSheet.Name, ThisWorkbook.path & "\testdata\AllAddresses_1_Addrs.csv"
    ' TODO rest of this test
TestFail:
    OutputTestFail Assert
End Sub
