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
' Doubles so totals such as expenditures can have decimals
Public q1 As Double
Public q2 As Double
Public q3 As Double
Public q4 As Double
Private pAnnual As Double
Public jan As Double
Public feb As Double
Public mar As Double
Public apr As Double
Public may As Double
Public jun As Double
Public jul As Double
Public aug As Double
Public sep As Double
Public oct As Double
Public nov As Double
Public dec As Double

Private pProgram As programType

Public Enum programType
    Unknown = 0
    Food = 1
    InfantNeeds = 2
    Both = 3
    RxAsst = 4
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

'@Description("Sets program from a service name. Rx Asst is its own program, Food and Infant Needs services on one row become Both")
Public Sub setProgram(ByVal service As String)
    If service = getProgramStr(RxAsst) Then
        pProgram = RxAsst
        Exit Sub
    End If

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


Private Function subZeroForDefault(ByVal num As Double) As Double
    If num = getDefaultLongVal() Then
        num = 0
    Else
        subZeroForDefault = num
    End If
End Function

Private Function subDefaultForZero(ByVal num As Double) As Double
    If num = 0 Then
        subDefaultForZero = getDefaultLongVal()
    Else
        subDefaultForZero = num
    End If
End Function

Private Function addToPossiblyDefault(ByVal possiblyDefault As Double, ByVal add As Double) As Double
    If possiblyDefault = getDefaultLongVal() And add > 0 Then
        addToPossiblyDefault = add
    Else
        addToPossiblyDefault = possiblyDefault + add
    End If
End Function

Public Sub addQuarterlyTotal(ByVal Total As QuarterlyTotal)
    q1 = addToPossiblyDefault(q1, Total.qTotal(one))
    q2 = addToPossiblyDefault(q2, Total.qTotal(two))
    q3 = addToPossiblyDefault(q3, Total.qTotal(three))
    q4 = addToPossiblyDefault(q4, Total.qTotal(four))
End Sub

Public Property Let annual(ByVal num As Double)
    pAnnual = num
End Property

Public Property Get annual() As Double
    If pAnnual = getDefaultLongVal() Then
        annual = subDefaultForZero(subZeroForDefault(q1) + subZeroForDefault(q2) + subZeroForDefault(q3) + subZeroForDefault(q4))
    Else
        annual = pAnnual
    End If
End Property

Public Sub addMonthlyTotal(ByVal Total As MonthlyTotal)
    jan = subDefaultForZero(Total.mTotal(m.jan))
    feb = subDefaultForZero(Total.mTotal(m.feb))
    mar = subDefaultForZero(Total.mTotal(m.mar))
    apr = subDefaultForZero(Total.mTotal(m.apr))
    may = subDefaultForZero(Total.mTotal(m.may))
    jun = subDefaultForZero(Total.mTotal(m.jun))
    jul = subDefaultForZero(Total.mTotal(m.jul))
    aug = subDefaultForZero(Total.mTotal(m.aug))
    sep = subDefaultForZero(Total.mTotal(m.sep))
    oct = subDefaultForZero(Total.mTotal(m.oct))
    nov = subDefaultForZero(Total.mTotal(m.nov))
    dec = subDefaultForZero(Total.mTotal(m.dec))
End Sub

