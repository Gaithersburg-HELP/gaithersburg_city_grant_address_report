Attribute VB_Name = "InterfaceButtons"
'@Folder "City_Grant_Address_Report.src"
Option Explicit

' Returns false if user has a filter enabled
Public Function MacroEntry(ByVal wsheetToReturn As Worksheet) As Boolean
    
    Dim i As Long
    For i = 1 To ThisWorkbook.Sheets.Count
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
    For i = 1 To ThisWorkbook.Sheets.Count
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

Public Sub PasteAddAddrsRecords()
    ' TODO
    
End Sub
