VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AddressTuple"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder "City_Grant_Address_Report.src.tuple"
Option Explicit

Implements Tuple

Public Enum InCityCode
    NotYetGburgValidated = 0
    NotYetAutocorrected = 1
    FailedAutocorrectInCity = 2
    FailedAutocorrectNotInCity = 3
    NeedToReverify = 4
    ValidNotInCity = 5
    ValidInCity = 6
    Uncorrectable = 7
End Enum

Private pID As String
Private pError As String
Private pInCity As InCityCode
Private pUserEdited As Boolean

Private pValidAddress As String
Private pValidUnitWithNum As String
Private pValidZipcode As String

Private pRawAddress As String
Private pRawUnitWithNum As String
Private pRawCity As String
Private pRawState As String
Private pRawZip As String

Private pGuestID As String

Private pGburgFormatRawAddress As Address
Private pGburgFormatValidAddress As Address

Public Property Get Tuple_ID() As String
    Tuple_ID = pID
End Property

Public Property Let Tuple_ID(ByVal id As String)
    pID = id
End Property

Public Property Get error() As String
    error = pError
End Property

Public Property Let error(ByVal err As String)
    pError = err
End Property

Public Property Get InCityStr() As String
    InCityStr = getInCityCodeStr(pInCity)
End Property

Public Property Get InCity() As InCityCode
    InCity = pInCity
End Property

'@Description("Call with a String or InCityCode to set the property")
' VBA properties don't allow overloading
Public Sub SetInCity(ByVal code As Variant)
    Select Case VarType(code)
        Case vbLong
            pInCity = code
        Case vbString
            Select Case code
                Case getInCityCodeStr(InCityCode.Uncorrectable)
                    pInCity = Uncorrectable
                Case getInCityCodeStr(InCityCode.FailedAutocorrectNotInCity)
                    pInCity = FailedAutocorrectNotInCity
                Case getInCityCodeStr(InCityCode.FailedAutocorrectInCity)
                    pInCity = FailedAutocorrectInCity
                Case getInCityCodeStr(InCityCode.NeedToReverify)
                    pInCity = NeedToReverify
                Case getInCityCodeStr(InCityCode.NotYetAutocorrected)
                    pInCity = NotYetAutocorrected
                Case getInCityCodeStr(InCityCode.ValidInCity)
                    pInCity = ValidInCity
                Case getInCityCodeStr(InCityCode.ValidNotInCity)
                    pInCity = ValidNotInCity
                ' Old (v3) In City values, e.g. from imported data
                Case "No"
                    pInCity = ValidNotInCity
                Case "Not correctable"
                    pInCity = Uncorrectable
                Case "Failed autocorrection and geocoded not in city"
                    pInCity = FailedAutocorrectNotInCity
                Case "Possible but failed autocorrection"
                    pInCity = FailedAutocorrectInCity
                Case "Not yet autocorrected"
                    pInCity = NotYetAutocorrected
                Case Else
                    pInCity = NotYetGburgValidated
            End Select
    End Select
End Sub

Public Property Get UserEdited() As Boolean
    UserEdited = pUserEdited
End Property

Public Property Let UserEdited(ByVal bool As Boolean)
    pUserEdited = bool
End Property

Public Property Get validAddress() As String
    validAddress = pValidAddress
End Property

Public Property Let validAddress(ByVal str As String)
    pValidAddress = str
End Property

Public Property Get validUnitWithNum() As String
    validUnitWithNum = pValidUnitWithNum
End Property

Public Property Let validUnitWithNum(ByVal str As String)
    pValidUnitWithNum = str
End Property

Public Property Get ValidZipcode() As String
    ValidZipcode = pValidZipcode
End Property

Public Property Let ValidZipcode(ByVal str As String)
    pValidZipcode = str
End Property

Public Sub SetValidAddress(ByVal addr As Address)
    ' USPS data is in all caps
    ' NOTE This turns O'Neill into O'neill but that shouldn't matter for Gburg db search
    validAddress = StrConv(addr.getAddressField(addressKey.streetAddress), vbProperCase)
    validUnitWithNum = StrConv(addr.getAddressField(addressKey.unitWithNum), vbProperCase)
    ValidZipcode = StrConv(addr.getAddressField(addressKey.zip), vbProperCase)
End Sub

Public Property Get RawAddress() As String
    RawAddress = pRawAddress
End Property

Public Property Let RawAddress(ByVal str As String)
    pRawAddress = str
End Property

'@Description("Checks street name from start position onwards for an abbreviated direction with spaces around it. If direction is found, returns it, otherwise returns """)
'@Ignore AssignedByValParameter
Private Function GetDirection(ByVal start As Long, ByVal street As String) As String
    If (street = "  ") Then
        GetDirection = vbNullString
        Exit Function
    End If
    If (start < 1) Then
        start = 1
    End If
    
    ' Add spaces to avoid e.g. Westland
    street = " " & street & " "
    If InStr(start, street, " NE ", vbTextCompare) Then
        GetDirection = "NE"
    ElseIf InStr(start, street, " NW ", vbTextCompare) Then
        GetDirection = "NW"
    ElseIf InStr(start, street, " SW ", vbTextCompare) Then
        GetDirection = "SW"
    ElseIf InStr(start, street, " SE ", vbTextCompare) Then
        GetDirection = "SE"
    ElseIf InStr(start, street, " N ", vbTextCompare) Then
        GetDirection = "N"
    ElseIf InStr(start, street, " E ", vbTextCompare) Then
        GetDirection = "E"
    ElseIf InStr(start, street, " S ", vbTextCompare) Then
        GetDirection = "S"
    ElseIf InStr(start, street, " W ", vbTextCompare) Then
        GetDirection = "W"
    Else
        GetDirection = vbNullString
    End If
End Function

'@Description("Splits unit into zero-based array of abbreviated unit type, unit num, additional words. If only one word, assumes unit is Apt")
'@Ignore AssignedByValParameter
Private Function SplitUnit(ByVal unitWithNum As String) As String()
    unitWithNum = CleanString(unitWithNum)
    
    ' https://pe.usps.com/text/pub28/28apc_003.htm#ep538629
    unitWithNum = Replace(unitWithNum, "Apartment", "Apt")
    unitWithNum = Replace(unitWithNum, "Building", "Bldg")
    unitWithNum = Replace(unitWithNum, "Basement", "Bsmt")
    unitWithNum = Replace(unitWithNum, "Department", "Dept")
    unitWithNum = Replace(unitWithNum, "Floor", "Fl")
    unitWithNum = Replace(unitWithNum, "Front", "Frnt")
    unitWithNum = Replace(unitWithNum, "Hanger", "Hngr")
    unitWithNum = Replace(unitWithNum, "Key", "Key")
    unitWithNum = Replace(unitWithNum, "Lobby", "Lbby")
    unitWithNum = Replace(unitWithNum, "Lot", "Lot")
    unitWithNum = Replace(unitWithNum, "Lower", "Lowr")
    unitWithNum = Replace(unitWithNum, "Ofc", "Office")
    unitWithNum = Replace(unitWithNum, "Penthouse", "Ph")
    unitWithNum = Replace(unitWithNum, "Pier", "Pier")
    unitWithNum = Replace(unitWithNum, "Rear", "Rear")
    unitWithNum = Replace(unitWithNum, "Room", "Rm")
    unitWithNum = Replace(unitWithNum, "Side", "Side")
    unitWithNum = Replace(unitWithNum, "Slip", "Slip")
    unitWithNum = Replace(unitWithNum, "Space", "Spc")
    unitWithNum = Replace(unitWithNum, "Suite", "Ste")
    unitWithNum = Replace(unitWithNum, "Stop", "Stop")
    unitWithNum = Replace(unitWithNum, "Trailer", "Trlr")
    unitWithNum = Replace(unitWithNum, "Unit", "Unit")
    unitWithNum = Replace(unitWithNum, "Upper", "Uppr")
    
    ' If # assume Apt
    unitWithNum = Replace(unitWithNum, "# ", "Apt ")
    unitWithNum = Replace(unitWithNum, "#", "Apt ")
    
    Dim splitArr() As String
    splitArr = Split(unitWithNum, " ")
    
    Select Case UBound(splitArr)
        Case 0
            ' several designators such as upper don't have a secondary number
            ' however, as of 2/8/24 Gaithersburg only has Unit, Bldg, Fl, Ste, Apt
            ' so not going to worry about those
            Select Case splitArr(0)
                Case "Bsmt", "Frnt", "Lbby", "Lowr", "Ofc", "Ph", "Rear", "Side", "Uppr"
                    SplitUnit = Split(splitArr(0) & ",", ",")
                Case Else ' assume Apt
                    SplitUnit = Split("Apt," & unitWithNum, ",")
            End Select
        Case -1
            ' unitWithNum was ""
            SplitUnit = Split(",", ",")
        Case 1
            ' 2 words
            SplitUnit = splitArr
        Case 2
            ' 3 words, assume Apt e.g. 103 Rm 1
            SplitUnit = Split("Apt " & unitWithNum, " ")
        Case Else
            SplitUnit = splitArr
    End Select
End Function

'@Description("Capitalizes Street Name with abbr. prefix, cap. abbr. Street Type, cap. abbr. Postfix")
Private Function getFormattedSplitAddr(ByVal returnRaw As Boolean) As Address
    Dim addr As String
    Dim unitWithNum As String

    If returnRaw Then
        addr = RawAddress
        unitWithNum = RawUnitWithNum
    Else
        addr = validAddress
        unitWithNum = validUnitWithNum
    End If
    
    addr = CleanString(addr)
    '@Ignore AssignmentNotUsed
    ' probably this bug: https://github.com/rubberduck-vba/Rubberduck/issues/6142
    unitWithNum = CleanString(unitWithNum)
    
    ' NOTE this function does some autocorrecting as well
    ' - Gaithersburg has O'Neill and Odend'hal, but Soxbox exports as Oneill (and Oneil misspelling) and Odendhal
    ' - Mccausland Pl renamed to Prism Pl
    addr = Replace(addr, "Oneill", "O'neill")
    addr = Replace(addr, "Oneil", "O'neill")
    addr = Replace(addr, "Odendhal", "Odend'hal")
    addr = Replace(addr, "Mccausland", "Prism")
    
    ' Add spaces to left and right of street name (temporarily) for replace operations (avoid e.g. Westland Dr)
    addr = " " & addr & " "
    addr = Replace(addr, " Northwest ", " NW ")
    addr = Replace(addr, " Southwest ", " SW ")
    addr = Replace(addr, " Northeast ", " NE ")
    addr = Replace(addr, " Southeast ", " SE ")
    addr = Replace(addr, " North ", " N ")
    addr = Replace(addr, " South ", " S ")
    addr = Replace(addr, " East ", " E ")
    addr = Replace(addr, " West ", " W ")
    addr = Trim$(addr)
    
    addr = Replace(addr, "Avenue", "Ave")
    addr = Replace(addr, "Boulevard", "Blvd")
    addr = Replace(addr, "Circle", "Cir")
    addr = Replace(addr, "Close", "Cls")
    addr = Replace(addr, "Court", "Ct")
    addr = Replace(addr, "Drive", "Dr")
    addr = Replace(addr, "Highway", "Hwy")
    addr = Replace(addr, "Lane", "Ln")
    addr = Replace(addr, "Mews", "Mews")
    addr = Replace(addr, "Parkway", "Pkwy")
    addr = Replace(addr, "Place", "Pl")
    addr = Replace(addr, "Road", "Rd")
    ' No 'Square' street type in Gaithersburg but it is present in street name
    'addr = Replace(addr, "Square", "Sq")
    addr = Replace(addr, "Street", "St")
    addr = Replace(addr, "Terrace", "Ter")
    '@Ignore AssignmentNotUsed
    ' probably this bug https://github.com/rubberduck-vba/Rubberduck/issues/6142
    addr = Replace(addr, "Way", "Way")

    Dim splitAddr As Address
    Set splitAddr = New Address

    Dim splitNumArr() As String
    ' Split Street Number from Street name
    splitNumArr = LWordTrim(addr)
    splitAddr.setAddressField addressKey.streetNum, splitNumArr(0)
    
    ' Remove periods, hyphens, not in street name
    ' see https://pe.usps.com/text/pub28/28c2_013.htm & https://pe.usps.com/text/dmm100/addressing-mail.htm
    splitNumArr(1) = Replace(splitNumArr(1), ".", vbNullString)
    splitNumArr(1) = Replace(splitNumArr(1), "-", vbNullString)
    
    Dim fullAddress As String
    fullAddress = splitNumArr(0) & " " & splitNumArr(1)
    splitAddr.setAddressField addressKey.streetAddress, fullAddress
    
    Dim streetPostfix As String
    streetPostfix = GetDirection(Len(addr) - 3, addr)
    Dim splitTypeArr() As String
    ' Remove postfix if it exists
    If streetPostfix <> vbNullString Then
        splitTypeArr = Lookup.RWordTrim(Lookup.RWordTrim(splitNumArr(1))(0))
    Else
        splitTypeArr = Lookup.RWordTrim(splitNumArr(1))
    End If
    
    splitAddr.setAddressField addressKey.PrefixedStreetname, splitTypeArr(0)
    splitAddr.setAddressField addressKey.streetType, splitTypeArr(1)
    splitAddr.setAddressField addressKey.Postfix, streetPostfix
    
    Dim splitUnitArr() As String
    splitUnitArr = SplitUnit(unitWithNum)
    
    splitAddr.setAddressField addressKey.unitType, splitUnitArr(0)
    ' NOTE remove unit from array and join the rest because sometimes will be given
    ' multiple secondary numbers e.g. Apt 102 # unt
    splitUnitArr(0) = vbNullString
    splitAddr.setAddressField addressKey.unitNum, Trim$(Join(splitUnitArr, " "))
    
    If splitAddr.getAddressField(addressKey.unitType) <> vbNullString Then
        splitAddr.setAddressField addressKey.Full, fullAddress & " " & _
                                                   splitAddr.getAddressField(addressKey.unitType) & _
                                                   " " & splitAddr.getAddressField(addressKey.unitNum)
    Else
        splitAddr.setAddressField addressKey.Full, fullAddress
    End If
    
    Set getFormattedSplitAddr = splitAddr
End Function

Public Property Get GburgFormatRawAddress() As Address
    If pGburgFormatRawAddress Is Nothing Then
        Set pGburgFormatRawAddress = getFormattedSplitAddr(True)
    End If
    Set GburgFormatRawAddress = pGburgFormatRawAddress
End Property

Public Property Get GburgFormatValidAddress() As Address
    If pGburgFormatValidAddress Is Nothing Then
        Set pGburgFormatValidAddress = getFormattedSplitAddr(False)
    End If
    Set GburgFormatValidAddress = pGburgFormatValidAddress
End Property

Public Property Get RawUnitWithNum() As String
    RawUnitWithNum = pRawUnitWithNum
End Property

Public Property Let RawUnitWithNum(ByVal str As String)
    pRawUnitWithNum = str
End Property

Public Property Get isCorrected() As Boolean
    isCorrected = ((validAddress <> vbNullString) And _
                            validAddress <> StrConv(RawAddress, vbProperCase)) Or _
                      ((validUnitWithNum <> vbNullString) And _
                            validUnitWithNum <> StrConv(RawUnitWithNum, vbProperCase)) Or _
                      ((ValidZipcode <> vbNullString) And (ValidZipcode <> RawZip) And (RawZip <> vbNullString))
End Property

Public Property Get RawCity() As String
    RawCity = pRawCity
End Property

Public Property Let RawCity(ByVal str As String)
    pRawCity = str
End Property

Public Property Get RawState() As String
    RawState = pRawState
End Property

Public Property Let RawState(ByVal str As String)
    pRawState = str
End Property

Public Property Get RawZip() As String
    RawZip = pRawZip
End Property

Public Property Let RawZip(ByVal str As String)
    pRawZip = Left$(Trim(str), 5)
End Property

Public Sub merge(ByVal tup As Tuple)
    Dim addressTup As AddressTuple
    Set addressTup = tup

    Dim addressChanged As Boolean
    addressChanged = (addressTup.RawAddress <> RawAddress) Or _
                     (addressTup.RawUnitWithNum <> RawUnitWithNum) Or _
                     (addressTup.RawCity <> RawCity) Or _
                     (addressTup.RawState <> RawState) Or _
                     (addressTup.RawZip <> RawZip)
    
    RawAddress = addressTup.RawAddress
    RawUnitWithNum = addressTup.RawUnitWithNum
    RawCity = addressTup.RawCity
    RawState = addressTup.RawState
    RawZip = addressTup.RawZip
    
    If addressChanged Then
        UserEdited = False
        SetInCity InCityCode.NotYetAutocorrected
        verifyIsCorrectable
        validAddress = vbNullString
        validUnitWithNum = vbNullString
        ValidZipcode = vbNullString
        
        Set pGburgFormatRawAddress = Nothing
        Set pGburgFormatValidAddress = Nothing
    End If
End Sub

Public Sub verifyIsCorrectable()
    Dim splitAddr() As String
    splitAddr = Split(Trim$(RawAddress), " ")
    
    Dim isCorrectable As Boolean
    Select Case UBound(splitAddr)
        Case -1 'null
            isCorrectable = False
        Case Else
            Dim hasNumber As Boolean
            Dim hasLetter As Boolean
            Dim i As Long
            For i = 1 To Len(RawAddress)
                Dim char As String
                char = Mid$(RawAddress, i, 1)
                If IsNumeric(char) Then hasNumber = True
                If Not IsNumeric(char) Then hasLetter = True
                If hasNumber And hasLetter Then Exit For
            Next
            isCorrectable = hasNumber And hasLetter
    End Select
    
    If Not isCorrectable Then
        SetInCity (InCityCode.Uncorrectable)
    End If
End Sub

Public Property Get zipcode() As String
    If ValidZipcode <> vbNullString Then
        zipcode = ValidZipcode
    Else
        zipcode = RawZip
    End If
End Property

