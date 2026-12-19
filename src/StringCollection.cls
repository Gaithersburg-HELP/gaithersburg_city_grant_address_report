VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StringCollection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Private pStrings As Collection

Private Sub Class_Initialize()
    Set pStrings = New Collection
End Sub

Public Sub addStr(ByVal str As String)
    pStrings.add (str)
End Sub

Public Property Get strings() As Collection
    Set strings = cloneCollection(pStrings)
End Property
