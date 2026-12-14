Attribute VB_Name = "SheetUtilities"
'@Folder "City_Grant_Address_Report.src"
Option Explicit

Public Sub setClipboardToBlankLine()
    ' copy a blank cell, other methods don't work, see issue #7
    PasteAddrsSheet.Cells.Item(1, 4).Copy
End Sub

Public Function sheetToCSVArray(ByVal sheetName As String, Optional ByVal rng As Range = Nothing) As String()
    ' From https://stackoverflow.com/a/37038840/13342792
    
    If rng Is Nothing Then
        ThisWorkbook.Worksheets.[_Default](sheetName).Unprotect
        ThisWorkbook.Worksheets.[_Default](sheetName).UsedRange.Offset(1, 0).Copy
    Else
        rng.Copy
    End If
    
    Dim TempWB As Workbook
    Set TempWB = Application.Workbooks.Add(1)
    ' NOTE following method sometimes fails (race condition?) if doing this in a new app
    ' or possibly started happening after protecting sheets or Application.Visible
    TempWB.Sheets.[_Default](1).Range("A1").PasteSpecial Paste:=xlPasteValues
    
    Dim MyFileName As String
    MyFileName = LibFileTools.GetLocalPath(ThisWorkbook.path) & "\test_" & sheetName & Format$(Time, "hh-mm-ss") & ".csv"
    
    Application.DisplayAlerts = False
    TempWB.SaveAs fileName:=MyFileName, FileFormat:=xlCSV, CreateBackup:=False, Local:=True
    TempWB.Close SaveChanges:=False
    Application.DisplayAlerts = True
    
    sheetToCSVArray = getCSV(MyFileName)
    Kill (MyFileName)
End Function


Public Sub CompareSheetCSV(ByVal Assert As Object, ByVal sheetName As String, ByVal csvPath As String, Optional ByVal rng As Range)
    Dim testArr() As String
    testArr = sheetToCSVArray(sheetName, rng)
    
    Dim correctArr() As String
    correctArr = getCSV(csvPath)
    
    Dim i As Long
    For i = LBound(correctArr, 1) To UBound(correctArr, 1)
        If i <= UBound(testArr) Then
            Assert.isTrue StrComp(correctArr(i), testArr(i)) = 0, "Diff. at " & sheetName & " row " & i & " vs correct file: " & csvPath
        Else
            Assert.Fail "Diff. at " & sheetName & " row " & i & "vs correct file: " & csvPath
        End If
    Next i
End Sub

Public Function getAPIKeyRng() As Range
    Set getAPIKeyRng = PasteAddrsSheet.Range("C1")
End Function

Public Function getVersionNum() As String
    getVersionNum = PasteAddrsSheet.Cells.Item(1, 1).Value
End Function

Public Function getUserEntryFieldsRng() As Range
    Set getUserEntryFieldsRng = Application.Intersect(AutocorrectAddrsSheet.Range("D:F"), getDataRng(AutocorrectAddrsSheet))
End Function

Public Function getUserEditedCol() As Long
    getUserEditedCol = 3
End Function

Public Function getVisitDateCol() As Long
    getVisitDateCol = 2
End Function

Public Function getDataRng(ByVal wsheet As Worksheet) As Range
    Set getDataRng = wsheet.UsedRange.Offset(2)
End Function

Public Sub ProtectSheet(ByVal wsheet As Worksheet)
    wsheet.Protect AllowFormattingColumns:=False, AllowFormattingRows:=False, AllowSorting:=True, AllowFiltering:=True
End Sub

Public Sub ClearAll()
    '@Ignore FunctionReturnValueDiscarded
    InterfaceButtons.MacroEntry ThisWorkbook.ActiveSheet
    Application.StatusBar = False
    
    Dim i As Long
    For i = 1 To ThisWorkbook.Sheets.Count
        getDataRng(ThisWorkbook.Sheets.[_Default](i)).ClearContents
    Next
    
   PasteRecordsSheet.Columns.Item(getVisitDateCol()).NumberFormat = "mm/dd/yyyy"
   PasteRxSheet.Columns.Item(getVisitDateCol()).NumberFormat = "mm/dd/yyyy"
End Sub


Public Sub TestSetupCleanup()
    If Not MacroEntry(PasteAddrsSheet) Then
        Err.Raise 514, Description:="Cannot run test with filters enabled"
    End If
        
    ClearAll
    MacroExit PasteAddrsSheet
End Sub
