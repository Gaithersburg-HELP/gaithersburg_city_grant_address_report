Attribute VB_Name = "RecordTuple"
'@Folder("City_Grant_Address_Report.src")
Option Explicit

Public Enum InCityCode
    FailedAutocorrectInCity = 0
    FailedAutocorrectNotInCity = 1
    ValidNotInCity = 2
    ValidInCity = 3
    Uncorrectable = 4
End Enum

Private pInCity As InCityCode

Public Property Get InCityStr() As String
    Select Case pInCity
        Case InCityCode.FailedAutocorrectInCity
            InCityStr = "Could be but failed autocorrection"
        Case InCityCode.FailedAutocorrectNotInCity
            InCityStr = "Failed autocorrection and geocoded not in city"
        Case InCityCode.ValidNotInCity
            InCityStr = "No"
        Case InCityCode.ValidInCity
            InCityStr = "Yes"
        Case InCityCode.Uncorrectable
            InCityStr = "Z_discard"
    End Select
End Property
