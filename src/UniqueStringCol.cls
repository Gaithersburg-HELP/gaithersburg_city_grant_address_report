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
' Listed before pStrings in buildList
Private pPriorityStrings As Scripting.Dictionary

Private Sub Class_Initialize()
    Set pStrings = New Scripting.Dictionary
    Set pPriorityStrings = New Scripting.Dictionary
End Sub

'@Description("Adds a string that buildList puts before all strings added with addStr")
Public Sub addPriorityStr(ByVal str As String)
    If pStrings.exists(str) Then pStrings.Remove str
    If Not pPriorityStrings.exists(str) Then
        pPriorityStrings.add str, 1
    End If
End Sub

Public Sub addArr(ByVal arr As Variant)
    Dim str As Variant
    For Each str In arr
        addStr CStr(str)
    Next
End Sub

Public Sub addStr(ByVal str As String)
    If pPriorityStrings.exists(str) Then Exit Sub
    If Not pStrings.exists(str) Then
        pStrings.add str, 1
    End If
End Sub

'@Description("Comma separated list of sorted priority strings, then sorted strings")
Public Function buildList() As String
    Dim list As String
    list = appendSorted(vbNullString, pPriorityStrings)
    buildList = appendSorted(list, pStrings)
End Function

Private Function appendSorted(ByVal list As String, ByVal strings As Scripting.Dictionary) As String
    Dim str As Variant
    Dim arr As Variant

    arr = sortArr(strings.Keys())

    For Each str In arr
        If list = vbNullString Then
            list = CStr(str)
        Else
            list = list & ", " & CStr(str)
        End If
    Next
    appendSorted = list
End Function
