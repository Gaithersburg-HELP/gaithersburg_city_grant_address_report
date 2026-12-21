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

Implements Tuple

Private pID As String
Public errors As String
Public visitDate As Date
Public service As String
Public firstName As String
Public lastName As String
Public householdTotal As Long
Public zeroToOneTotal As Long
Public oneToSeventeenTotal As Long
Public eighteenPlusTotal As Long

Public Property Get Tuple_ID() As String
    Tuple_ID = pID
End Property

Public Property Let Tuple_ID(ByVal id As String)
    pID = id
End Property

Public Property Get initials() As String
    initials = getInitials(firstName & " " & lastName)
End Property
