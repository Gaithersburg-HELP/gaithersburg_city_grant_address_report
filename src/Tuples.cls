VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tuples"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder "City_Grant_Address_Report.src.tuple"
'@IgnoreModule ProcedureNotUsed
'ProcedureNotUsed is Rubberduck bug
Option Explicit

Private pTuples As Scripting.Dictionary

Private Property Get tupleDict() As Scripting.Dictionary
    If pTuples Is Nothing Then
        Set pTuples = New Scripting.Dictionary
    End If
    Set tupleDict = pTuples
End Property

Public Property Get IDs() As Variant()
    IDs = tupleDict.Keys
End Property

Public Property Get exists(ByVal id As String) As Boolean
    exists = tupleDict.exists(id)
End Property

Public Property Get tuple(ByVal id As String) As tuple
    Set tuple = tupleDict.item(id)
End Property

Public Property Get length() As Long
    length = tupleDict.count
End Property

Public Sub add(ByVal tup As tuple)
    If exists(tup.id) Then
        Dim tup2 As tuple
        Set tup2 = tupleDict.item(tup.id)
        tup2.merge tup
    Else
        tupleDict.add tup.id, tup
    End If
End Sub
