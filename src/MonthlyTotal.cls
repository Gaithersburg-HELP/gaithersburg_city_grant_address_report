VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MonthlyTotal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Private pMonthlyTotals(11) As Long

Public Enum m
    jan = 1
    feb = 2
    mar = 3
    apr = 4
    may = 5
    jun = 6
    jul = 7
    aug = 8
    sep = 9
    oct = 10
    nov = 11
    dec = 12
End Enum

Public Sub increment(ByVal visitDate As Date, Optional ByVal addVal As Long = 1)
    pMonthlyTotals(month(visitDate) - 1) = pMonthlyTotals(month(visitDate) - 1) + addVal
End Sub

Public Function mTotal(ByVal month As m)
    mTotal = pMonthlyTotals(month - 1)
End Function

