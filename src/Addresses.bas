Attribute VB_Name = "Addresses"
'@Folder("City_Grant_Address_Report.src")
Option Explicit

Private Function loadAddrFromAddrsSheet(ByVal row As Long) As AddressTuple
    Dim addrRng As Range
    Set addrRng = getDataRng(AutocorrectAddrsSheet)
    
    Dim addr As AddressTuple
    Set addr = New AddressTuple
    
    addr.error = addrRng.Cells(row, getErrorCol()).Value
    addr.SetInCity addrRng.Cells(row, getInCityCol()).Value
    addr.UserEdited = CBool(addrRng.Cells(row, getUserEditedCol()).Value)
    addr.validAddress = addrRng.Cells(row, getValidatedAddressCol()).Value
    addr.validUnitWithNum = addrRng.Cells(row, 5).Value
    addr.ValidZipcode = addrRng.Cells(row, 6).Value
    addr.RawAddress = addrRng.Cells(row, 7).Value
    addr.RawUnitWithNum = addrRng.Cells(row, 8).Value
    addr.RawCity = addrRng.Cells(row, 9).Value
    addr.RawState = addrRng.Cells(row, 10).Value
    addr.RawZip = addrRng.Cells(row, 11).Value
    addr.Tuple_ID = addrRng.Cells(row, 12).Value
        
    Set loadAddrFromAddrsSheet = addr
End Function

Public Function loadAddresses() As AddressTuples
    Dim addresses As AddressTuples
    Set addresses = New AddressTuples
    
    Dim addressRange As Range
    Set addressRange = getDataRng(AutocorrectAddrsSheet)
    
    If addressRange.Cells(1, getUserEditedCol()).Value = vbNullString Then
        Set loadAddresses = addresses
        Exit Function
    End If
    
    Dim appStatus As Variant
    If Application.StatusBar = False Then appStatus = False Else appStatus = Application.StatusBar
    
    Application.StatusBar = "Loading address 1 of " & getBlankRow(AutocorrectAddrsSheet).row
    
    Dim i As Long
    i = 1
    Do While i <= addressRange.rows.count
        Dim Address As AddressTuple
        Set Address = loadAddrFromAddrsSheet(i)
        
        addresses.add Address
        i = i + 1
        
        Application.StatusBar = "Loading address " & i & " of " & addressRange.rows.count
    Loop
    
    Application.StatusBar = appStatus

    Set loadAddresses = addresses
End Function

Private Function loadAddrFromPastedSheet(ByVal row As Long) As AddressTuple
    Dim addrRng As Range
    Set addrRng = getDataRng(PasteRecordsSheet)
    
    Dim addr As AddressTuple
    Set addr = New AddressTuple
    
    addr.Tuple_ID = addrRng.Cells(row, getRecordIDCol()).Value
    addr.RawAddress = addrRng.Cells(row, 7).Value
    addr.RawUnitWithNum = addrRng.Cells(row, 8).Value
    addr.RawCity = addrRng.Cells(row, 9).Value
    addr.RawState = addrRng.Cells(row, 10).Value
    addr.RawZip = addrRng.Cells(row, 11).Value
    
    addr.verifyIsCorrectable
    
    Set loadAddrFromPastedSheet = addr
End Function

'@Description("Validates raw address against Gaithersburg database and sets InCityCode. Sets validated address if validated. Returns true if the address is in Gaithersburg database, false otherwise")
Private Function validateGburgRawAddress(ByVal addr As AddressTuple) As Boolean
    Dim gburgAddress As Address
    Set gburgAddress = Lookup.gburgQuery(addr.GburgFormatRawAddress.getAddressField(addressKey.Full))
    
    If gburgAddress.getAddressField(addressKey.Full) <> vbNullString Then
        addr.SetInCity InCityCode.ValidInCity
        'NOTE this lookup can do some autocorrecting so set validated address to match
        addr.SetValidAddress gburgAddress
        validateGburgRawAddress = True
    Else
        addr.SetInCity InCityCode.NotYetAutocorrected
        validateGburgRawAddress = False
    End If
End Function

'@Description("Autocorrects address using Google API, then validates against Gaithersburg database and sets InCityCode")
Private Sub autocorrectAndValidateGburgAddress(ByVal addr As AddressTuple, ByVal autocorrectValidated As Boolean)
    Dim addressAPIKey As String
    addressAPIKey = getAPIKeys().item(addressValidationKeyname)
        
    Dim isDPVConfirmed As Boolean
    isDPVConfirmed = False

    Dim minLongitude As Double
    Dim maxLongitude As Double
    Dim minLatitude As Double
    Dim maxLatitude As Double

    Dim validatedAddr As Address

    If autocorrectValidated Then
        Set validatedAddr = Lookup.googleValidateQuery( _
                                addr.GburgFormatValidAddress.getAddressField(addressKey.Full), _
                                addr.RawCity, _
                                addr.RawState, _
                                addr.RawZip, addressAPIKey)
    Else
        Set validatedAddr = Lookup.googleValidateQuery( _
                                addr.GburgFormatRawAddress.getAddressField(addressKey.Full), _
                                addr.RawCity, _
                                addr.RawState, _
                                addr.RawZip, addressAPIKey)
    End If

    minLongitude = validatedAddr.getGeoField(geoKey.minLongitude)
    maxLongitude = validatedAddr.getGeoField(geoKey.maxLongitude)
    minLatitude = validatedAddr.getGeoField(geoKey.minLatitude)
    maxLatitude = validatedAddr.getGeoField(geoKey.maxLatitude)

    If validatedAddr.getAddressField(addressKey.Full) <> vbNullString Then
        isDPVConfirmed = True
    End If
    
    addr.SetValidAddress validatedAddr
    ' Note that this does NOT use Google's addressKey.Full, this builds GburgFormatValidAddress from Google validated fields
    Dim gburgAddress As Address
    Set gburgAddress = Lookup.gburgQuery(addr.GburgFormatValidAddress.getAddressField(addressKey.Full))

    If (gburgAddress.getAddressField(addressKey.Full) <> vbNullString) Then
        ' NOTE addresses such as 600 S Frederick Ave which are in Gaithersburg database but
        ' NOT DPV deliverable will still be marked as valid

        ' in theory this should be the same as Google's valid address, but gburgQuery could return different zip
        addr.SetValidAddress gburgAddress

        Dim isSingleMatch As Boolean
        isSingleMatch = False

        ' Addresses with unit will always match even if raw unit is incorrect
        ' because Gaithersburg has the same address without unit in their database
        ' However, some addresses like 497 Quince Orchard Rd are Motel 6 and unit can be dropped safely
        ' because there's only one match in Gaithersburg database
        ' Check for this and fail autocorrection if dropped raw unit and more than one match
        ' However user edited records should be allowed because sometimes unit number is wrong and can't be corrected
        If addr.InCity = NeedToReverify And _
           addr.validUnitWithNum = vbNullString And _
           addr.RawUnitWithNum <> vbNullString Then
            Dim count As Long
            count = Lookup.gburgPartialQuery(gburgAddress.getAddressField(addressKey.Full))
            If count = 1 Then
                isSingleMatch = True
            Else
                addr.SetInCity InCityCode.FailedAutocorrectInCity
            End If
        Else
            isSingleMatch = True
        End If
        If isSingleMatch Then
            addr.SetInCity InCityCode.ValidInCity
        End If
    Else
        If (addr.ValidZipcode = "20877" Or _
            addr.ValidZipcode = "20878" Or _
            addr.ValidZipcode = "20879") And _
            Lookup.possibleInGburgQuery(minLongitude, minLatitude, maxLongitude, maxLatitude) Then
                ' Gaithersburg database does not match USPS database on multiple addresses such as:
                ' - 110-150 Chevy Chase St Unit 102 > should be Apt 102
                ' - 25 Chestnut St Unit A > should be Ste A
                ' - 319 N Summit Dr > should be Ave
                ' - USPS returns 738 Quince Orch instead of Quince Orchard for some reason
                addr.SetInCity InCityCode.FailedAutocorrectInCity
        Else
            If isDPVConfirmed Then
                addr.SetInCity InCityCode.ValidNotInCity
            Else
                addr.SetInCity InCityCode.FailedAutocorrectNotInCity
            End If
        End If
    End If
End Sub

Public Sub validateAddress(ByVal addr As AddressTuple)
    Dim addressAPIKey As String
    addressAPIKey = getAPIKeys().item(addressValidationKeyname)
    
    Select Case addr.InCity
        Case InCityCode.FailedAutocorrectInCity, Uncorrectable, InCityCode.ValidInCity, InCityCode.ValidNotInCity, InCityCode.FailedAutocorrectNotInCity
            Exit Sub
        Case InCityCode.NotYetGburgValidated, InCityCode.NotYetAutocorrected, InCityCode.NeedToReverify
            addr.error = vbNullString
            
            Dim rawIsValid As Boolean
            rawIsValid = False
            If addr.InCity = InCityCode.NotYetGburgValidated Then
                rawIsValid = validateGburgRawAddress(addr)
            End If
            If Not rawIsValid Then
                If addr.InCity = InCityCode.NotYetAutocorrected Then
                    autocorrectAndValidateGburgAddress addr, False
                End If
                If addr.InCity = InCityCode.NeedToReverify Then
                    autocorrectAndValidateGburgAddress addr, True
                End If
            End If
    End Select
End Sub

Public Sub addAddresses()
    ' Save application status bar to restore it later
    Dim appStatus As Variant
    If Application.StatusBar = False Then appStatus = False Else appStatus = Application.StatusBar
    
    Application.StatusBar = "Loading addresses"
        
    Dim addresses As AddressTuples
    Set addresses = loadAddresses()
    
    ' Sort by ascending visit date so later addresses override older ones
    SortRecords
    
    Dim pastedRng As Range
    Set pastedRng = getDataRng(PasteRecordsSheet)
    
    Dim i As Long
    i = 1
    Dim addrToAdd As AddressTuple
    Dim tup As Tuple
    Do While i <= pastedRng.rows.count
        Set addrToAdd = loadAddrFromPastedSheet(i)
        Set tup = addrToAdd
        
        addresses.add tup
        
        Application.StatusBar = "Adding record " & (i) & " of " & (pastedRng.rows.count)
        ' yield execution so Excel remains responsive and user can hit Esc
        DoEvents
        i = i + 1
    Loop
    
    validateAndTotalAddresses addresses
      
    Application.StatusBar = appStatus
End Sub

Public Sub validateAndTotalAddresses(Optional ByVal addresses As AddressTuples = Nothing)
    Dim appStatus As Variant
    If Application.StatusBar = False Then appStatus = False Else appStatus = Application.StatusBar

    If addresses Is Nothing Then
        Set addresses = loadAddresses()
    End If
    
    Dim addrTup As AddressTuple
    Dim i As Long
    i = 1
    Dim IDs As Variant
    IDs = addresses.IDs
    
    Do While i <= addresses.length
        Set addrTup = addresses.Tuple(IDs(i - 1))
        On Error GoTo ValidationError
        validateAddress addrTup
ValidationError:
        If (err.Number <> 0) Then
            addrTup.error = "Retry query: " & err.Description
        End If
        
        Application.StatusBar = "Validating record " & i & " of " & addresses.length
        i = i + 1
        DoEvents
    Loop
    
    Dim rng As Range
    Set rng = getDataRng(AutocorrectAddrsSheet)
    rng.ClearContents
    
    i = 1
    Do While i <= addresses.length
        Dim tup As AddressTuple
        Set addrTup = addresses.Tuple(IDs(i - 1))
        rng.Cells(i, getErrorCol()).Value = addrTup.error
        rng.Cells(i, getInCityCol()).Value = addrTup.InCityStr
        rng.Cells(i, getUserEditedCol()).Value = addrTup.UserEdited
        rng.Cells(i, getValidatedAddressCol()).Value = addrTup.validAddress
        rng.Cells(i, 5).Value = addrTup.validUnitWithNum
        rng.Cells(i, 6).Value = addrTup.ValidZipcode
        rng.Cells(i, 7).Value = addrTup.RawAddress
        rng.Cells(i, 8).Value = addrTup.RawUnitWithNum
        rng.Cells(i, 9).Value = addrTup.RawCity
        rng.Cells(i, 10).Value = addrTup.RawState
        rng.Cells(i, 11).Value = addrTup.RawZip
        rng.Cells(i, 12).Value = addrTup.Tuple_ID
        
        Application.StatusBar = "Writing address " & i & " of " & addresses.length
        i = i + 1
        DoEvents
    Loop
    
    SortAddresses
    
    totals.computeAndWriteNonRxTotals addresses
    
    Application.StatusBar = appStatus
End Sub

Public Function importAddresses(Optional ByVal csvPath As String)
    Dim wbook As Workbook
    Set wbook = FileUtilities.getWorkbook(csvPath)
    
    If wbook Is Nothing Then
        Exit Function
    End If
    
    getDataRng(AutocorrectAddrsSheet).ClearContents
    
    Dim versionNum As String
    versionNum = getVersionNum(wbook.Worksheets.[_Default](1))
    
    'v4 is a complete change in sheet format
    If InStr(1, versionNum, "version 3") Then
        wbook.Worksheets.[_Default]("Needs Autocorrect").UsedRange.Offset(1, 0).Resize(, 11).Copy
        PasteRecords AutocorrectAddrsSheet
        
        wbook.Worksheets.[_Default]("Addresses").UsedRange.Offset(1, 0).Resize(, 11).Copy
        PasteRecords AutocorrectAddrsSheet
        
        wbook.Worksheets.[_Default]("Discards").UsedRange.Offset(1, 0).Resize(, 11).Copy
        PasteRecords AutocorrectAddrsSheet
    Else
        getDataRng(wbook.Worksheets.[_Default](AutocorrectAddrsSheet.name)).Copy
        PasteRecords AutocorrectAddrsSheet, False
    End If
    
    ' Clear clipboard before closing to avoid "there is a large amount of info on the clipboard" dialog
    setClipboardToBlankLine
    wbook.Close
End Function
