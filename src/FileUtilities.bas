Attribute VB_Name = "FileUtilities"
'@Folder("City_Grant_Address_Report.src")
Option Explicit

Public Const addressValidationKeyname As String = "address_key"

Public Function getWorkbook(Optional ByVal csvPath As String) As Workbook
    If csvPath <> vbNullString Then
        Set getWorkbook = Workbooks.Open(fileName:=csvPath)
        Exit Function
    End If

    Dim fDialog As FileDialog
    Dim selectedFile As String

    ' Create a FileDialog object
    Set fDialog = Application.FileDialog(msoFileDialogFilePicker)

    ' Customize the FileDialog (optional)
    With fDialog
        .title = "Select a File"  ' Dialog box title
        .AllowMultiSelect = False  ' Allow only single file selection
        .InitialFileName = LibFileTools.GetLocalPath(ThisWorkbook.path)   ' Set a default starting folder
        ' Add file filters if needed (Example)
        .Filters.Clear
        .Filters.add "Excel Files", "*.xlsm"
    End With

    ' Show the dialog. If user selects a file:
    If fDialog.Show = -1 Then
        selectedFile = fDialog.SelectedItems.item(1)  ' Get the selected file's path
        ' Do something with the file, e.g., open it:
        Set getWorkbook = Workbooks.Open(fileName:=selectedFile)
    Else
        Set getWorkbook = Nothing
    End If
End Function

' Returns a dictionary of API keys
Public Function getAPIKeys() As Scripting.Dictionary
    On Error GoTo APIerror
    
    Dim apiKeysDict As Object
    Set apiKeysDict = CreateObject("Scripting.Dictionary")
    Dim addressKey As String
    addressKey = getAPIKeyRng().Value
    
    If addressKey = vbNullString Then
        err.Raise 513
    End If
    
    apiKeysDict.add addressValidationKeyname, addressKey
    
    Set getAPIKeys = apiKeysDict
    Exit Function

APIerror:
    err.Raise 513, Description:="no API address key, cannot continue"
End Function

' Expects a complete file path to CSV
' Returns a zero-based one dimensional array of each row in CSV
Public Function getCSV(ByVal path As String) As String()
    On Error GoTo CSVError
    
    Dim fileSO As FileSystemObject
    Dim fileTS As TextStream
    Set fileSO = New FileSystemObject
    Set fileTS = fileSO.OpenTextFile(LibFileTools.GetLocalPath(path), ForReading, False, TristateUseDefault)
    
    Dim fileArr() As String
    fileArr = Split(fileTS.ReadAll, vbNewLine)
    getCSV = fileArr
    Exit Function
    
CSVError:
    err.Raise 513
End Function
