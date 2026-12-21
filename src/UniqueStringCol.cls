VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UniqueStringCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Private pStrings As Scripting.Dictionary

Private Sub Class_Initialize()
    Set pStrings = New Scripting.Dictionary
End Sub

Public Sub addArr(ByVal arr As Variant)
    Dim str As Variant
    For Each str In arr
        addStr CStr(str)
    Next
End Sub

Public Sub addStr(ByVal str As String)
    If Not pStrings.exists(str) Then
        pStrings.add str, 1
    End If
End Sub

Public Function buildList() As String
    Dim str As Variant
    Dim list As String
    Dim arr As Variant
    
    arr = sortArr(pStrings.Keys())
    
    For Each str In arr
        If list = vbNullString Then
            list = CStr(str)
        Else
            list = list & ", " & CStr(str)
        End If
    Next
    buildList = list
End Function
