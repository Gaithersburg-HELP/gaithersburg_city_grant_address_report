VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NonRxTuple"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder "City_Grant_Address_Report.src.tuple"
Option Explicit

Implements tuple

Private pID As String

Public Property Get Tuple_ID() As String
    Tuple_ID = pID
End Property

Public Property Let Tuple_ID(ByVal id As String)
    pID = id
End Property

Public Sub Tuple_Merge(ByVal tup As tuple)

End Sub
