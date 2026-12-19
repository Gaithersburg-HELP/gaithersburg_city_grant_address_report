Attribute VB_Name = "AutocorrectIntegrationTest"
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

Private Sub PasteTestRecords(ByVal csvPath As String, ByVal pasteFn As String, Optional ByVal wsheet As Worksheet, Optional ByVal skipError As Boolean)
    ' Must be called before copying
    MacroEntry PasteRecordsSheet
    
    Dim bookToCopy As Workbook
    Set bookToCopy = Workbooks.Open(csvPath)
    Dim rngToCopy As Range
    Set rngToCopy = bookToCopy.Sheets.[_Default](1).UsedRange.Offset(1, 0)
    
    ' Skip header row and last test notes column
    Set rngToCopy = rngToCopy.Resize(rngToCopy.rows.count - 1, rngToCopy.Columns.count - 1)
    rngToCopy.Copy
    
    ThisWorkbook.Activate
    If IsMissing(wsheet) Then
        Application.Run pasteFn
    Else
        Application.Run pasteFn, wsheet, skipError
    End If
    
    setClipboardToBlankLine
    
    bookToCopy.Close
End Sub

Public Sub PasteByMacro(ByVal csvPath As String, ByVal wsheet As Worksheet, Optional ByVal skipError As Boolean = True)
    PasteTestRecords csvPath, "PasteRecords", wsheet, skipError
End Sub

Public Sub PasteByUserAddrsTestRecords(ByVal csvPath As String)
    PasteTestRecords csvPath, "InterfaceButtons.PasteAddAddrsRecords"
End Sub

Public Sub OutputTestFail(ByVal Assert As Object)
    Assert.Fail "Test raised an error: #" & err.Number & " - " & err.Description
End Sub

'@TestMethod
Public Sub TestAllAddresses_1()
    On Error GoTo TestFail
    
    Fakes.MsgBox.Returns vbYes
    
    MacroEntry PasteRecordsSheet
    PasteByUserAddrsTestRecords ThisWorkbook.path & "\testdata\AllAddresses_1.csv"
    
    Fakes.MsgBox.Verify.Once
    CompareSheetCSV Assert, AutocorrectAddrsSheet.Name, ThisWorkbook.path & "\testdata\AllAddresses_1_Addrs.csv"
 
    Exit Sub
TestFail:
    OutputTestFail Assert
End Sub
