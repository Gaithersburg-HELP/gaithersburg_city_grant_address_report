VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "QuarterlyTotal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Private pQuarterlyTotals(3) As Long

Public Enum q
    one = 0
    two = 1
    three = 2
    four = 3
End Enum

Public Sub increment(ByVal visitDate As Date)
    Select Case Month(visitDate)
        Case 7 To 9
            pQuarterlyTotals(0) = pQuarterlyTotals(0) + 1
        Case 10 To 12
            pQuarterlyTotals(1) = pQuarterlyTotals(1) + 1
        Case 1 To 3
            pQuarterlyTotals(2) = pQuarterlyTotals(2) + 1
        Case 4 To 6
            pQuarterlyTotals(3) = pQuarterlyTotals(3) + 1
    End Select
End Sub

Public Function qTotal(ByVal quarter As q)
    qTotal = pQuarterlyTotals(quarter)
End Function
