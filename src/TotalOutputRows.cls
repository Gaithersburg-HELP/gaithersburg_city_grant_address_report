VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TotalOutputRows"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Private pRows As Collection

Private Sub Class_Initialize()
    Set pRows = New Collection
End Sub

Public Sub addRow(ByVal row As TotalOutputRow)
    pRows.add row
End Sub

Public Function row(ByVal i As Long) As TotalOutputRow
    Set row = pRows.item(i)
End Function

Public Property Get rows() As Collection
    Set rows = pRows
End Property
