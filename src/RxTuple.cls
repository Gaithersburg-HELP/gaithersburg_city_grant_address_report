VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RxTuple"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder "City_Grant_Address_Report.src.tuple"
Option Explicit

Implements Tuple

Private pID As String
Public visitDate As Date
Public totalCost As Double
Private pMedications As Scripting.Dictionary

Private Sub Class_Initialize()
    Set pMedications = New Scripting.Dictionary
End Sub

Public Property Get Tuple_ID() As String
    Tuple_ID = pID
End Property

Public Property Let Tuple_ID(ByVal id As String)
    pID = id
End Property

'@Description("Dictionary of Rx guest names to Dictionaries whose keys are the medication names that guest received on this visit. All glasses become 'Eyeglasses', all eye exams become 'Eye exam'")
Public Property Get medications() As Scripting.Dictionary
    Set medications = pMedications
End Property

Public Property Get hasRx() As Boolean
    hasRx = pMedications.count > 0
End Property

'@Description("Loads a row of the pasted Rx sheet. Columns: 1 errors, 2 visit date, 3 guest ID, 4-21 six groups of (Rx guest name, medication, cost), 22 total Rx cost")
Public Sub loadFromPasted(ByVal row As Range)
    visitDate = CDate(row.Cells(1, 2).Value)
    pID = row.Cells(1, 3).Value
    If IsNumeric(row.Cells(1, 22).Value) Then totalCost = CDbl(row.Cells(1, 22).Value)

    Dim prevName As String
    prevName = vbNullString

    Dim j As Long
    For j = 1 To 6
        Dim medication As String
        medication = Trim$(row.Cells(1, 2 + (3 * j)).Value)
        If medication = vbNullString Then GoTo NextName

        Dim guestName As String
        guestName = Trim$(row.Cells(1, 1 + (3 * j)).Value)
        If guestName = vbNullString Then
            If prevName <> vbNullString Then
                ' Assume previous name
                guestName = prevName
            Else
                ' This branch should never be reached since in real data #1 is never missing
                ' Assume ID if no previous name
                guestName = pID
            End If
        End If

        guestName = CleanString(guestName)
        prevName = guestName

        If isEyeglasses(medication) Then
            medication = EYEGLASSES_RX
        ElseIf InStr(1, CleanString(medication), "eye exam", vbTextCompare) > 0 Then
            ' Keep both words so eye exams don't become "Eye"
            medication = EYE_EXAM_RX
        Else
            ' Replace - ; : with space
            ' Get proper cased first word of medication
            medication = Replace(medication, "-", " ", vbTextCompare)
            medication = Replace(medication, ";", " ", vbTextCompare)
            medication = Replace(medication, ":", " ", vbTextCompare)
            medication = LWordTrim(Trim$(medication))(0)
            medication = StrConv(medication, vbProperCase)
            If medication = vbNullString Then GoTo NextName
        End If

        If Not pMedications.exists(guestName) Then
            pMedications.add guestName, New Scripting.Dictionary
        End If
        If Not pMedications.item(guestName).exists(medication) Then
            pMedications.item(guestName).add medication, True
        End If
NextName:
    Next j
End Sub

'@Description("True if medication contains 'glasses', ignoring case")
Private Function isEyeglasses(ByVal medication As String) As Boolean
    isEyeglasses = InStr(1, medication, "glasses", vbTextCompare) > 0
End Function
