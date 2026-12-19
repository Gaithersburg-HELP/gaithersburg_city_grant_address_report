Attribute VB_Name = "InterfaceButtons"
'@Folder "City_Grant_Address_Report.src"
Option Explicit

'@Description("Destroys any selection for copying/cutting - must be called before copying data from another sheet. Returns false if user has a filter enabled")
Public Function MacroEntry(ByVal wsheetToReturn As Worksheet) As Boolean
    
    Dim i As Long
    For i = 1 To ThisWorkbook.Sheets.count
        Dim wsheet As Worksheet
        Set wsheet = ThisWorkbook.Sheets.[_Default](i)
        
        If wsheet.FilterMode = True Then
            MsgBox "Disable filter on " & wsheet.Name & " and try again"
            MacroEntry = False
            Exit Function
        End If
        
        ThisWorkbook.Sheets.[_Default](i).AutoFilterMode = False
        
        wsheet.Unprotect
    Next
    
    ' NOTE If program encountered an error, status bar won't be reset, so reset it now
    Application.StatusBar = False
    AutocorrectAddrsSheet.macroIsRunning = True
    wsheetToReturn.Activate
    MacroEntry = True
End Function


Public Sub MacroExit(ByVal wsheetToReturn As Worksheet)
    Dim i As Long
    For i = 1 To ThisWorkbook.Sheets.count
        Dim wsheet As Worksheet
        Set wsheet = ThisWorkbook.Sheets.[_Default](i)
        
        wsheet.Unprotect
        wsheet.AutoFilterMode = False
        wsheet.UsedRange.Offset(1, 0).AutoFilter
        ProtectSheet wsheet
    Next
    
    Application.StatusBar = False
    wsheetToReturn.Activate
    AutocorrectAddrsSheet.macroIsRunning = False
End Sub

Public Sub PasteRecords(ByVal sheet As Worksheet, Optional ByVal skipError As Boolean = True)
    ' Cannot call MacroEntry since that would destroy the selection for copying
    sheet.Activate
    sheet.Unprotect
    Application.ScreenUpdating = False

    Dim startCol As Long
    If skipError Then
        startCol = getDataStartCol()
    Else
        startCol = 1
    End If

    getBlankRow(sheet.Name).Cells.item(1, startCol).PasteSpecial Paste:=xlPasteValues
    
    sheet.Cells.item(1, 1).Select
    sheet.Protect
    Application.ScreenUpdating = True
End Sub

'@EntryPoint
Public Sub PasteAddAddrsRecords()
    Dim confirmResponse As VbMsgBoxResult
    confirmResponse = MsgBox("Are you sure you wish to paste records and add addresses to the database?", vbYesNo + vbQuestion, "Confirmation")
    If confirmResponse = vbNo Then
        Exit Sub
    End If

    PasteRecordsSheet.Activate
    PasteRecords PasteRecordsSheet
    
    If Not MacroEntry(ThisWorkbook.ActiveSheet) Then Exit Sub
    
    addresses.addAddresses
    addresses.validateAndTotalAddresses
    
    MacroExit AutocorrectAddrsSheet
End Sub
