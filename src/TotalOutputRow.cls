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
Private pAnnual As Long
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

Private pProgram As programType

Public Enum programType
    Unknown = 0
    Food = 1
    InfantNeeds = 2
    Both = 3
End Enum

Public services As UniqueStringCol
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
    pAnnual = getDefaultLongVal()
    Set services = New UniqueStringCol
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

Public Property Get program() As programType
    program = pProgram
End Property

Public Sub setProgram(ByVal service As String)
    Dim progType As programType
    If isInfantNeedsService(service) Then
        progType = InfantNeeds
    Else
        progType = Food
    End If
    Select Case pProgram
        Case Food
            If progType = InfantNeeds Then
                pProgram = Both
            End If
        Case InfantNeeds
            If progType = Food Then
                pProgram = Both
            End If
        Case Unknown
            pProgram = progType
    End Select
End Sub


Private Function subZeroForDefault(ByVal num As Long) As Long
    If num = getDefaultLongVal() Then
        num = 0
    Else
        subZeroForDefault = num
    End If
End Function

Private Function subDefaultForZero(ByVal num As Long) As Long
    If num = 0 Then
        subDefaultForZero = getDefaultLongVal()
    Else
        subDefaultForZero = num
    End If
End Function

Private Function addToPossiblyDefault(ByVal possiblyDefault As Long, ByVal add As Long) As Long
    If possiblyDefault = getDefaultLongVal() And add > 0 Then
        addToPossiblyDefault = add
    Else
        addToPossiblyDefault = possiblyDefault + add
    End If
End Function

Public Sub addQuarterlyTotal(ByVal total As QuarterlyTotal)
    q1 = addToPossiblyDefault(q1, total.qTotal(one))
    q2 = addToPossiblyDefault(q2, total.qTotal(two))
    q3 = addToPossiblyDefault(q3, total.qTotal(three))
    q4 = addToPossiblyDefault(q4, total.qTotal(four))
End Sub

Public Property Let annual(ByVal num As Long)
    pAnnual = num
End Property

Public Property Get annual() As Long
    If pAnnual = getDefaultLongVal() Then
        annual = subDefaultForZero(subZeroForDefault(q1) + subZeroForDefault(q2) + subZeroForDefault(q3) + subZeroForDefault(q4))
    Else
        annual = pAnnual
    End If
End Property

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

