Attribute VB_Name = "FileUtilities"
'@Folder("City_Grant_Address_Report.src")
Option Explicit

Public Const addressValidationKeyname As String = "address_key"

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
