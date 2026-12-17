VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Address"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("City_Grant_Address_Report.src")
Option Explicit

Private pAddress As Scripting.Dictionary

Public Enum addressKey
    streetAddress = -1 ' StreetNum + PrefixedStreetName + StreetType + Postfix
    Full = 0 ' StreetAddress + UnitType + UnitNum
    streetNum = 1
    PrefixedStreetname = 2 ' Prefix + Street Name only, no StreetType or Postfix
    StreetType = 3
    Postfix = 4
    unitType = 5
    unitNum = 6
    unitWithNum = 7
    zip = 8
End Enum

Public Enum geoKey
    minLongitude = 9
    maxLongitude = 10
    minLatitude = 11
    maxLatitude = 12
End Enum

Private Sub Class_Initialize()
    Set pAddress = New Scripting.Dictionary
    pAddress.add addressKey.streetAddress, vbNullString
    pAddress.add addressKey.Full, vbNullString
    pAddress.add addressKey.streetNum, vbNullString
    pAddress.add addressKey.PrefixedStreetname, vbNullString
    pAddress.add addressKey.StreetType, vbNullString
    pAddress.add addressKey.Postfix, vbNullString
    pAddress.add addressKey.unitType, vbNullString
    pAddress.add addressKey.unitNum, vbNullString
    pAddress.add addressKey.unitWithNum, vbNullString
    pAddress.add addressKey.zip, vbNullString
    pAddress.add geoKey.minLongitude, 0
    pAddress.add geoKey.maxLongitude, 0
    pAddress.add geoKey.minLatitude, 0
    pAddress.add geoKey.maxLatitude, 0
End Sub

Public Sub setAddressField(ByVal key As addressKey, ByVal val As String)
    pAddress.Item(key) = val
End Sub

Public Function getAddressField(ByVal key As addressKey) As String
    getAddressField = pAddress.Item(key)
End Function

Public Sub setGeoField(ByVal key As geoKey, ByVal val As Double)
    pAddress.Item(key) = val
End Sub

Public Function getGeoField(ByVal key As geoKey) As Double
    getGeoField = pAddress.Item(key)
End Function
