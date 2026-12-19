VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TotalOutput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Public title As String
Public includedServices As StringCollection
Public excludedServices As StringCollection
Public totalRows As TotalOutputRows

Private Sub Class_Initialize()
    Set includedServices = New StringCollection
    Set excludedServices = New StringCollection
    Set totalRows = New TotalOutputRows
End Sub



