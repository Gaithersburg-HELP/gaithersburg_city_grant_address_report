Attribute VB_Name = "SheetUtilities"
'@Folder "City_Grant_Address_Report.src"
Option Explicit

Public Const DATE_FORMAT As String = "yyyy-mm-dd hh:mm:ss"

Public Sub setClipboardToBlankLine()
    ' copy a blank cell, other methods don't work, see issue #7
    PasteRecordsSheet.Cells.item(1, 4).Copy
End Sub

Public Function getProgramStr(ByVal progType As programType) As String
    Select Case progType
        Case programType.Unknown
            getProgramStr = vbNullString
        Case Food
            getProgramStr = "Food"
        Case InfantNeeds
            getProgramStr = "Infant Needs"
        Case Both
            getProgramStr = "Food / Infant Needs"
        Case RxAsst
            getProgramStr = "Rx Asst"
    End Select
End Function

Public Function isInfantNeedsService(ByVal service As String) As Boolean
    If (Not (InStr(1, service, "baby", vbTextCompare) > 0)) And _
       (Not (InStr(1, service, "formula", vbTextCompare) > 0)) Then
        isInfantNeedsService = False
    Else
        isInfantNeedsService = True
    End If
End Function

Public Function getDefaultLongVal() As Long
    getDefaultLongVal = -1
End Function

'@Description("Does NOT clone object items")
Public Function cloneCollection(ByVal col As Collection) As Collection
    Dim result As Collection
    Set result = New Collection
    Dim item As Variant
    For Each item In col
        result.add item
    Next
    Set cloneCollection = result
End Function

Public Function sheetToCSVArray(ByVal sheetName As String, Optional ByVal rng As Range = Nothing) As String()
    ' From https://stackoverflow.com/a/37038840/13342792
    
    If rng Is Nothing Then
        ThisWorkbook.Worksheets.[_Default](sheetName).Unprotect
        ThisWorkbook.Worksheets.[_Default](sheetName).UsedRange.Offset(1, 0).Copy
    Else
        rng.Copy
    End If
    
    Dim TempWB As Workbook
    Set TempWB = Application.Workbooks.add(1)
    ' NOTE following method sometimes fails (race condition?) if doing this in a new app
    ' or possibly started happening after protecting sheets or Application.Visible
    ' Don't use xlPasteValues, clobbers dates
    TempWB.Sheets.[_Default](1).Range("A1").PasteSpecial Paste:=xlPasteFormulasAndNumberFormats
    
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
    Set getAPIKeyRng = PasteRecordsSheet.Range("C1")
End Function

'@Description("Returns blank row after all data, assuming given column is filled in last row")
Public Function getBlankRow(ByVal sheet As Worksheet) As Range
    Dim col As Long
    col = 3
    
    Select Case sheet.name
        Case RxTotalsSheet.name, NonRxTotalsSheet.name
            col = 1
    End Select
    
    Set getBlankRow = sheet.rows.item(sheet.rows.item(sheet.rows.count).Cells(1, col).End(xlUp).row + 1)
End Function


Public Function getVersionNum(Optional ByVal wsheet As Worksheet) As String
    If wsheet Is Nothing Then
        getVersionNum = PasteRecordsSheet.Cells.item(1, 1).Value
    Else
        getVersionNum = wsheet.Cells.item(1, 1).Value
    End If
End Function

Public Function getUserEntryFieldsRng() As Range
    Set getUserEntryFieldsRng = Application.Intersect(AutocorrectAddrsSheet.Range("D:F"), getDataRng(AutocorrectAddrsSheet))
End Function

Public Function getInCityCodeStr(ByVal code As InCityCode) As String
    Select Case code
        Case InCityCode.FailedAutocorrectInCity
            getInCityCodeStr = "Could be but failed autocorrection"
        Case InCityCode.NotYetAutocorrected
            getInCityCodeStr = "Need autocorrection"
        Case InCityCode.NeedToReverify
            getInCityCodeStr = "Need to reverify"
        Case InCityCode.FailedAutocorrectNotInCity
            getInCityCodeStr = "No: Failed autocorrection and geocoded not in city"
        Case InCityCode.ValidNotInCity
            getInCityCodeStr = "No: Valid address"
        Case InCityCode.ValidInCity
            getInCityCodeStr = "Yes"
        Case InCityCode.Uncorrectable
            getInCityCodeStr = "Z_discard"
        Case Else 'vbNullString are always sorted to the bottom when sorting sheets
            getInCityCodeStr = vbNullString
    End Select
End Function

Public Function getInCityCol() As Long
    getInCityCol = 2
End Function

Public Function getUserEditedCol() As Long
    getUserEditedCol = 3
End Function

Public Function getVisitDateCol() As Long
    getVisitDateCol = 2
End Function

Public Function getSheetDescriptorRng(ByVal wsheet As Worksheet) As Range
    Set getSheetDescriptorRng = wsheet.Cells(1, 1)
End Function

Public Function getFirstRowNum() As Long
    getFirstRowNum = 3
End Function

'@Description("If data is blank, returns first blank row. Otherwise all rows should have data.")
Public Function getDataRng(ByVal wsheet As Worksheet) As Range
    ' Cannot use UsedRange, known to be calculated weirdly and to add some number of blank rows
    Dim blank As Range
    Set blank = getBlankRow(wsheet)
    If blank.row = getFirstRowNum() Then
        Set getDataRng = blank
    Else
        Dim lastCol As Long
        lastCol = wsheet.Cells(getFirstRowNum() - 1, 1).End(xlToRight).Column
        Set getDataRng = wsheet.rows(CStr(getFirstRowNum()) & ":" & CStr(blank.row - 1)).Resize(, lastCol)
    End If
End Function

Public Sub ProtectSheet(ByVal wsheet As Worksheet)
    wsheet.Protect AllowFormattingColumns:=False, AllowFormattingRows:=False, AllowSorting:=True, AllowFiltering:=True
End Sub

Public Sub ClearRecord(wsheet As Worksheet)
    getDataRng(wsheet).ClearContents
    wsheet.Columns.item(getVisitDateCol()).NumberFormat = DATE_FORMAT
End Sub

Public Sub ClearAll()
    '@Ignore FunctionReturnValueDiscarded
    InterfaceButtons.MacroEntry ThisWorkbook.ActiveSheet
    Application.StatusBar = False
    
    Dim i As Long
    For i = 1 To ThisWorkbook.Sheets.count
        getDataRng(ThisWorkbook.Sheets.[_Default](i)).ClearContents
    Next

    PasteRecordsSheet.Columns.item(getVisitDateCol()).NumberFormat = DATE_FORMAT
    PasteRxSheet.Columns.item(getVisitDateCol()).NumberFormat = DATE_FORMAT
End Sub

Public Sub TestSetupCleanup()
    If Not MacroEntry(PasteRecordsSheet) Then
        err.Raise 514, Description:="Cannot run test with filters enabled"
    End If
        
    ClearAll
    MacroExit PasteRecordsSheet
End Sub

'@Description("Replaces 2 or 3 spaces with single space with nullstring, returns result as ProperCase")
'@Ignore AssignedByValParameter
Public Function CleanString(ByVal str As String) As String
    str = Trim$(str)
    str = Replace(str, "   ", " ")
    str = Replace(str, "  ", " ")
    ' Street numbers can have periods, see https://pe.usps.com/text/pub28/28c2_013.htm
    CleanString = StrConv(str, vbProperCase)
End Function

'@Description("Upper case first letter of each word.")
Public Function getInitials(ByVal fullName As String) As String
    Dim nameSplitArr() As String
    nameSplitArr = RWordTrim(fullName)

    Dim firstName As String
    Dim lastName As String
    firstName = nameSplitArr(0)
    lastName = nameSplitArr(1)

    Dim cleanLastName As String
    cleanLastName = CleanString(lastName)
    ' Last names beginning with "Mc" should have next letter capitalized
    If Left$(cleanLastName, 2) = "Mc" Then
        cleanLastName = "Mc" & UCase$(Mid$(cleanLastName, 3, 1)) & Mid$(cleanLastName, 4, 99)
    End If
    
    Dim cleanName As String
    cleanName = CleanString(firstName) & " " & cleanLastName

    Dim init As String
    init = vbNullString
    Dim words() As String
    words = Split(cleanName, " ")
    Dim word As Variant
    For Each word In words
        init = init & UCase$(Left$(word, 1))
    Next word
    getInitials = init
End Function


'@Description("Trims off first word. Returns [trimmed first word with no spaces, rest of string with no spaces before (blank if only one word)]")
Public Function LWordTrim(ByVal str As String) As String()
    Dim firstWord As String
    Dim spaceIndex As Long
    spaceIndex = InStr(1, str, " ", vbTextCompare)
    If (spaceIndex <> 0) Then
        firstWord = Left$(str, spaceIndex - 1)
        LWordTrim = Split(firstWord & "|" & Right$(str, Len(str) - spaceIndex), "|")
    Else
        LWordTrim = Split(str & "|", "|")
    End If
End Function

Public Function getValidatedAddressCol() As Long
    getValidatedAddressCol = 4
End Function

Public Function getRawAddressCol() As Long
    getRawAddressCol = 7
End Function

Public Function getErrorCol() As Long
    getErrorCol = 1
End Function

Public Sub SortAddresses()
    Dim rng As Range
    Set rng = getDataRng(AutocorrectAddrsSheet)
    
    Dim row As Variant
    For Each row In rng.rows
        ' insert second word of address into temporary sort column to right of data
        ' NOTE don't use column to left of data, when tests fail then sometimes this
        ' column doesn't get deleted
        row.Offset(0, 1).Cells(1, rng.Columns.count).Value = LWordTrim(LWordTrim(row.Cells(1, getRawAddressCol()).Value)(1))(0)
    Next row
    
    Dim rngWithSortCol As Range
    Set rngWithSortCol = rng.Resize(ColumnSize:=rng.Columns.count + 1)

    rngWithSortCol.Sort _
        key1:=rngWithSortCol.Cells.item(1, getInCityCol()), _
        key2:=rngWithSortCol.Cells.item(1, getErrorCol()), _
        key3:=rngWithSortCol.Cells.item(1, rngWithSortCol.Columns.count), _
        order1:=xlAscending, Order2:=xlAscending, Order3:=xlAscending, _
        Header:=xlNo
        
    rngWithSortCol.Columns.item(rngWithSortCol.Columns.count).EntireColumn.Clear
End Sub

Public Sub SortRecord(ByVal wsheet As Worksheet)
    Dim rng As Range
    Set rng = getDataRng(wsheet)
    
    rng.Sort _
        key1:=rng.Cells.item(1, getVisitDateCol()), _
        order1:=xlAscending, Header:=xlNo
End Sub

Public Sub SortRecords()
    SortRecord PasteRecordsSheet
    SortRecord PasteRxSheet
End Sub

Public Function getReportStNoCol() As Long
    getReportStNoCol = 2
End Function

Public Function getReportStNameCol() As Long
    getReportStNameCol = 3
End Function

Public Function getReportInitialCol() As Long
    getReportInitialCol = 9
End Function

Public Function getReportStTypeCol() As Long
    getReportStTypeCol = 4
End Function

Public Function getReportAptNoCol() As Long
    getReportAptNoCol = 6
End Function

Public Function getRecordIDCol() As Long
    getRecordIDCol = 4
End Function

Public Function getDataStartCol() As Long
    getDataStartCol = getErrorCol() + 1
End Function

Private Sub SortReport(ByVal wsheet As Worksheet)
    wsheet.Activate
    getDataRng(wsheet).Select
    With wsheet.Sort
        .SortFields.Clear
        .SortFields.add key:=Selection.Columns(getReportStNameCol()), Order:=xlAscending
        .SortFields.add key:=Selection.Columns(getReportStNoCol()), Order:=xlAscending
        .SortFields.add key:=Selection.Columns(getReportAptNoCol()), Order:=xlAscending
        .SortFields.add key:=Selection.Columns(getReportInitialCol()), Order:=xlAscending
        .Header = xlNo
        .SetRange Selection
        .Apply
    End With
End Sub

Public Sub SortReports()
    SortReport NonRxReportSheet
    SortReport RxReportSheet
End Sub

Public Function sortArr(ByRef arr As Variant) As Variant()
    Dim sorted() As Variant
    sorted = arr
    
    ' Bubble sort
    Dim i As Long
    Dim j As Long
    Dim temp As Variant
    For i = LBound(sorted) To UBound(sorted) - 1
        For j = i + 1 To UBound(sorted)
            If sorted(i) > sorted(j) Then
                temp = sorted(i)
                sorted(i) = sorted(j)
                sorted(j) = temp
            End If
        Next j
    Next i
    sortArr = sorted
End Function

Public Function colToArray(ByVal col As Collection) As Variant()
    Dim item As Variant
    Dim arr() As Variant
    ReDim arr(col.count - 1)
    
    Dim i As Long
    For Each item In col
        arr(i) = item
        i = i + 1
    Next
    
    colToArray = arr
End Function

Public Function arrayToCol(ByRef arr() As Variant) As Collection
    Dim item As Variant
    Dim col As Collection
    Set col = New Collection
    
    For Each item In arr
        col.add item
    Next
    
    Set arrayToCol = col
End Function


Public Function sortCol(ByVal col As Collection) As Collection
    Dim arr() As Variant
    arr = sortArr(colToArray(col))
    Set sortCol = arrayToCol(arr)
End Function
