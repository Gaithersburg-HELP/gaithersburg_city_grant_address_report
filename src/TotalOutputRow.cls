VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TotalOutputRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src.totals")
Option Explicit

Public title As String
Public q1 As Long
Public q2 As Long
Public q3 As Long
Public q4 As Long
Public annual As Long
Public jan As Long
Public feb As Long
Public mar As Long
Public apr As Long
Public may As Long
Public jun As Long
Public jul As Long
Public aug As Long
Public sep As Long
Public oct As Long
Public nov As Long
Public dec As Long

Public services As String
Public organization As String
Public streetNo As String
Public streetName As String
Public streetType As String
Public unit As String
Public unitNum As String
Public city As String
Public state As String
Public initials As String
Public numHouseholdMembers As Long
Public numAdults As Long
Public numChildren As Long

Private Sub Class_Initialize()
    q1 = getDefaultLongVal()
    q2 = getDefaultLongVal()
    q3 = getDefaultLongVal()
    q4 = getDefaultLongVal()
    annual = getDefaultLongVal()
    jan = getDefaultLongVal()
    feb = getDefaultLongVal()
    mar = getDefaultLongVal()
    apr = getDefaultLongVal()
    may = getDefaultLongVal()
    jun = getDefaultLongVal()
    jul = getDefaultLongVal()
    aug = getDefaultLongVal()
    sep = getDefaultLongVal()
    oct = getDefaultLongVal()
    nov = getDefaultLongVal()
    dec = getDefaultLongVal()
End Sub

Private Function subDefaultForZero(ByVal num As Long)
    If num = 0 Then
        subDefaultForZero = getDefaultLongVal()
    Else
        subDefaultForZero = num
    End If
End Function

Public Sub addQuarterlyTotal(ByVal total As QuarterlyTotal)
    q1 = total.qTotal(one)
    q2 = total.qTotal(two)
    q3 = total.qTotal(three)
    q4 = total.qTotal(four)
    annual = q1 + q2 + q3 + q4
End Sub

Public Sub addMonthlyTotal(ByVal total As MonthlyTotal)
    jan = subDefaultForZero(total.mTotal(m.jan))
    feb = subDefaultForZero(total.mTotal(m.feb))
    mar = subDefaultForZero(total.mTotal(m.mar))
    apr = subDefaultForZero(total.mTotal(m.apr))
    may = subDefaultForZero(total.mTotal(m.may))
    jun = subDefaultForZero(total.mTotal(m.jun))
    jul = subDefaultForZero(total.mTotal(m.jul))
    aug = subDefaultForZero(total.mTotal(m.aug))
    sep = subDefaultForZero(total.mTotal(m.sep))
    oct = subDefaultForZero(total.mTotal(m.oct))
    nov = subDefaultForZero(total.mTotal(m.nov))
    dec = subDefaultForZero(total.mTotal(m.dec))
End Sub

