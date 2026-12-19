VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AddressTuples"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder "City_Grant_Address_Report.src.tuple"
'@IgnoreModule ProcedureNotUsed
'ProcedureNotUsed is Rubberduck bug
Option Explicit

Private pTuples As Scripting.Dictionary

Private Property Get addressTupleDict() As Scripting.Dictionary
    If pTuples Is Nothing Then
        Set pTuples = New Scripting.Dictionary
    End If
    Set addressTupleDict = pTuples
End Property

Public Property Get IDs() As Variant()
    IDs = addressTupleDict.Keys
End Property

Public Property Get exists(ByVal id As String) As Boolean
    exists = addressTupleDict.exists(id)
End Property

Public Property Get tuple(ByVal id As String) As AddressTuple
    Set tuple = addressTupleDict.item(id)
End Property

Public Property Get length() As Long
    length = addressTupleDict.count
End Property

Public Sub add(ByVal tup As AddressTuple)
    If exists(tup.Tuple_ID) Then
        Dim tup2 As AddressTuple
        Set tup2 = addressTupleDict.item(tup.Tuple_ID)
        tup2.merge tup
    Else
        addressTupleDict.add tup.Tuple_ID, tup
    End If
End Sub
