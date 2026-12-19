Attribute VB_Name = "Lookup"
'@Folder("City_Grant_Address_Report.src")
Option Explicit

'@Description("Executes query and returns JSON dictionary. Dictionary will be Nothing if there is an error")
Private Function sendQuery(ByVal requestMethod As String, ByVal url As String, _
                           ByVal contentType As String, ByVal payload As String) As Scripting.Dictionary
    Dim service As Object
    Set service = New MSXML2.XMLHTTP60
    
    Dim queryResult As String
    
    With service
        .Open requestMethod, url, False
        .setRequestHeader "Content-Type", contentType
        .send payload
        
        Do While .readyState <> 4
            DoEvents
        Loop
        
        If .Status >= 400 And .Status <= 599 Then
            queryResult = CStr(.Status) + " - " + .statusText
            If .responseText <> vbNullString Then
                queryResult = queryResult + vbCrLf & .responseText
            End If
            ' Google API quota limit is 429
            If .Status <> 429 Then Debug.Print "Error " + queryResult, vbCritical, "Connection"
            Set sendQuery = Nothing
        ElseIf .responseText <> vbNullString Then
            ' Debug.Print .responseText
            Set sendQuery = JsonConverter.ParseJson(.responseText)
        Else
            Set sendQuery = Nothing
        End If
    End With
End Function

'@Description("Returns number of features in ArcGIS query result. Returns -1 if query failed")
'or ArcGIS returned an error instead of features
Public Function featureCount(ByVal jsonResult As Scripting.Dictionary) As Long
    If jsonResult Is Nothing Then
        featureCount = -1
    ElseIf Not jsonResult.exists("features") Then
        featureCount = -1
    Else
        featureCount = jsonResult.item("features").count
    End If
End Function

'@Description("Executes REST query on Gaithersburg ArcGIS website Core_Address, returns number of results. Raises 513 if there's an error"
' Expects Gaithersburg address with no unit type or number
Public Function gburgPartialQuery(ByVal fullAddress As String) As Long
    ' ' is escaped as ''
    Dim formatAddress As String
    formatAddress = Replace(fullAddress, "'", "''")

    
    Dim queryString As String
    queryString = "https://maps.gaithersburgmd.gov/arcgis/rest/services/layers/GaithersburgCityAddresses/MapServer/0/query?" & _
        "f=json&" & "returnGeometry=false&" & _
        "outFields=Full_Address,Address_Number,Road_Prefix_Dir,Road_Name,Road_Type,Road_Post_Dir,Unit_Type,Unit_Number,Zip_Code&" & _
        "where=Core_Address%20LIKE%20%27" & _
        WorksheetFunction.EncodeURL(formatAddress) & "%27"
           
    Dim jsonResult As Scripting.Dictionary
    Set jsonResult = sendQuery("GET", queryString, "application/x-www-form-urlencoded", vbNullString)
    
    If featureCount(jsonResult) = -1 Then
        err.Raise 513
    Else
        gburgPartialQuery = featureCount(jsonResult)
    End If
End Function

'@Description("Executes REST query on Gaithersburg ArcGIS to see if address is in city or not, returns address dictionary of validated fields. Raises 513 if there's an error")
' Expects Gaithersburg full formatted address
' Returns address dictionary of validated fields. All keys will exist but may be set to vbNullString or 0
' - If all address fields validated, AddressKey.Full will not be vbNullString
' - Since only one feature will be returned if not searching with wildcard %,
'   will always be a fully validated address or vbNullString
' - If query fails, AddressKey.Full will be vbNullString
' - Gaithersburg lookup can change zipcode, format of address, addition of Apt, etc.
Public Function gburgQuery(ByVal fullAddress As String) As Address
    Dim validatedAddress As Address
    Set validatedAddress = New Address
    
    ' ' is escaped as ''
    Dim formatAddress As String
    formatAddress = Replace(fullAddress, "'", "''")

    
    Dim queryString As String
    queryString = "https://maps.gaithersburgmd.gov/arcgis/rest/services/layers/GaithersburgCityAddresses/MapServer/0/query?" & _
        "f=json&" & "returnGeometry=false&" & _
        "outFields=Full_Address,Address_Number,Road_Prefix_Dir,Road_Name,Road_Type,Road_Post_Dir,Unit_Type,Unit_Number,Zip_Code&" & _
        "where=Full_Address%20LIKE%20%27" & _
        WorksheetFunction.EncodeURL(formatAddress) & "%27"
           
    Dim jsonResult As Scripting.Dictionary
    Set jsonResult = sendQuery("GET", queryString, "application/x-www-form-urlencoded", vbNullString)
    
    If featureCount(jsonResult) = -1 Then
        err.Raise 513
    End If
    
    If featureCount(jsonResult) > 0 Then
        ' Since searching on Full_Address, expect only one feature to be returned
        Dim gburgAddress As Scripting.Dictionary
        Set gburgAddress = jsonResult.item("features").item(1).item("attributes")
        
        validatedAddress.setAddressField addressKey.streetNum, gburgAddress.item("Address_Number")
        
        If gburgAddress.item("Road_Prefix_Dir") <> vbNullString Then
            validatedAddress.setAddressField addressKey.PrefixedStreetname, _
                                             gburgAddress.item("Road_Prefix_Dir") & " " & _
                                             gburgAddress.item("Road_Name")
        Else
            validatedAddress.setAddressField addressKey.PrefixedStreetname, _
                                             gburgAddress.item("Road_Name")
        End If
        
        validatedAddress.setAddressField addressKey.streetType, gburgAddress.item("Road_Type")
        validatedAddress.setAddressField addressKey.Postfix, gburgAddress.item("Road_Post_Dir")
        validatedAddress.setAddressField addressKey.unitType, gburgAddress.item("Unit_Type")
        validatedAddress.setAddressField addressKey.unitNum, gburgAddress.item("Unit_Number")
        validatedAddress.setAddressField addressKey.zip, gburgAddress.item("Zip_Code")
        
        validatedAddress.setAddressField addressKey.streetAddress, _
                                         validatedAddress.getAddressField(addressKey.streetNum) & " " & _
                                         validatedAddress.getAddressField(addressKey.PrefixedStreetname) & " " & _
                                         validatedAddress.getAddressField(addressKey.streetType)
        If validatedAddress.getAddressField(addressKey.Postfix) <> vbNullString Then
            validatedAddress.setAddressField addressKey.streetAddress, _
                                             validatedAddress.getAddressField(addressKey.streetAddress) & " " & _
                                             validatedAddress.getAddressField(addressKey.Postfix)
        End If
        
        If validatedAddress.getAddressField(addressKey.unitType) <> vbNullString Then
            validatedAddress.setAddressField addressKey.unitWithNum, _
                                             validatedAddress.getAddressField(addressKey.unitType) & " " & _
                                             validatedAddress.getAddressField(addressKey.unitNum)
            validatedAddress.setAddressField addressKey.Full, _
                                             validatedAddress.getAddressField(addressKey.streetAddress) & " " & _
                                             validatedAddress.getAddressField(addressKey.unitWithNum)
        Else
            validatedAddress.setAddressField addressKey.Full, _
                                             validatedAddress.getAddressField(addressKey.streetAddress)
        End If
    End If
    Set gburgQuery = validatedAddress
End Function

'@Description("Trims off last word including space before. Returns [trimmed string, trimmed last word (blank if only one word)]")
Public Function RWordTrim(ByVal str As String) As String()
    Dim lastWord As String
    Dim spaceIndex As Long
    spaceIndex = InStrRev(str, " ", -1, vbTextCompare)
    If (spaceIndex <> 0) Then
        lastWord = Right$(str, Len(str) - spaceIndex)
        RWordTrim = Split(Left$(str, spaceIndex - 1) & "|" & lastWord, "|")
    Else
        RWordTrim = Split(str & "|", "|")
    End If
End Function

'@Description("Executes REST query on Google Address Validation API to validate and autocorrect, returns address dictionary.")
' Returns address dictionary of AddressKey Full, StreetAddress, UnitWithNum, Zip, min/max lat/long
' - All other keys are set to vbNullString
' - If all fields validated, AddressKey.Full will not be vbNullString
'@Ignore AssignedByValParameter
Public Function googleValidateQuery(ByVal fullAddress As String, ByVal city As String, _
                                    ByVal state As String, ByVal zip As String, _
                                    ByVal apiKey As String) As Address
    Dim url As String
    url = "https://addressvalidation.googleapis.com/v1:validateAddress?key=" & apiKey

    ' Adding Gaithersburg does work: 15119 frederick rd, gaithersburg, md corrects to Rockville, MD (instead of Woodbine, MD)
    If city = vbNullString Then city = "Gaithersburg"
    If state = vbNullString Then state = "MD"
    If zip = vbNullString Then zip = "20878"

    ' using enableUspsCass returns inferior results
    ' see https://issuetracker.google.com/issues/325309557
    Dim payload As String
    payload = "{""address"": {""regionCode"":""US""," & _
                """locality"": """ & city & """," & _
                """administrativeArea"": """ & state & """," & _
                """postalCode"": """ & zip & """," & _
                """addressLines"": [""" & fullAddress & """]}}"
                
    Dim jsonResult As Scripting.Dictionary
    Set jsonResult = sendQuery("POST", url, "application/json", payload)
    
    Set googleValidateQuery = parseGoogleValidation(jsonResult)
End Function

'@Description("Parses JSON dictionary returned by Google Address Validation API. Returns address dictionary as described for googleValidateQuery. Raises 513 if unable to parse the response")
Public Function parseGoogleValidation(ByVal jsonResult As Scripting.Dictionary) As Address
    Dim validatedAddress As Address
    Set validatedAddress = New Address

    On Error GoTo JsonError
    ' Go with USPS CASS address response first, cannot trust Google components
    ' E.g. 600 s frederik dr at 100, gburg, md, 20877, usa: Google components keeps "at 100" instead of Ste 100
    ' see https://issuetracker.google.com/issues/325302835

    If jsonResult.item("result").exists("uspsData") Then
        Dim uspsFullAddress As String
        uspsFullAddress = jsonResult.item("result").item("uspsData").item("standardizedAddress").item("firstAddressLine")
        
        Dim validPrimary As Boolean
        validPrimary = False
        Dim validSecondary As Boolean
        validSecondary = False
        ' USPS will sometimes return secondary even if unable to verify
        Dim secondaryReturned As Boolean
        secondaryReturned = False
        
        ' For DPV confirmation values, https://developers.google.com/maps/documentation/address-validation/handle-us-address
        ' Short circuiting does not exist in VBA
        If jsonResult.item("result").item("uspsData").exists("dpvConfirmation") Then
            Select Case jsonResult.item("result").item("uspsData").item("dpvConfirmation")
                Case "Y"
                    validatedAddress.setAddressField addressKey.Full, uspsFullAddress
                    validPrimary = True
                    
                    If jsonResult.item("result").item("verdict").item("validationGranularity") = "SUB_PREMISE" Then
                        validSecondary = True
                        secondaryReturned = True
                    End If
                Case "S"
                    validPrimary = True
                    secondaryReturned = True
                Case "D"
                    validPrimary = True
            End Select
        End If
        
        ' Cannot rely on hasInferredComponents to check if address changed (always true when ZIP extension is not provided)
        ' Cannot rely on hasReplacedComponents either, only true if e.g. city is replaced
        ' google "replaced" or "spellCorrected" is not always present
        '   i.e. "fredrick" doesn't show spellcorrected but "frederik" does
        
        validatedAddress.setAddressField addressKey.zip, jsonResult.item("result").item("uspsData") _
                                                         .item("standardizedAddress").item("zipCode")
        
        ' TODO? If not dpv confirmed, Get list of street names from Gaithersburg, Autocorrect to closest street name
        
        Dim streetAddress As String
        streetAddress = vbNullString
        
        If validPrimary Then streetAddress = uspsFullAddress
        
        If secondaryReturned Then
            ' see https://public-dhhs.ne.gov/nfocus/HowDoI/howdoi/usps_address_unit_types.htm
            
            Dim splitRWordArr() As String
            splitRWordArr = RWordTrim(uspsFullAddress)
            
            ' several designators such as upper don't have a secondary number
            ' however, as of 2/8/24 Gaithersburg only has Unit, Bldg, Fl, Ste, Apt
            ' so not going to worry about those
            Select Case splitRWordArr(1)
                Case "BSMT", "FRNT", "LBBY", "LOWR", "OFC", "PH", "REAR", "SIDE", "UPPR"
                    If validSecondary Then
                        validatedAddress.setAddressField addressKey.unitType, splitRWordArr(1)
                        validatedAddress.setAddressField addressKey.unitWithNum, splitRWordArr(1)
                    End If
                    streetAddress = splitRWordArr(0)
                Case Else
                    Dim splitUnitArr() As String
                    splitUnitArr = RWordTrim(splitRWordArr(0))

                    If validSecondary Then
                        
                        ' As of 2/27/24, USPS returns 150 Chevy Chase St Apt 102 # Unt when given Unt 102
                        Dim actualUnit As String
                        Dim actualNum As String
                        
                        Select Case splitUnitArr(1)
                            Case "APT", "BLDG", "DEPT", "FL", "HNGR", "KEY", "LOT", _
                                 "PIER", "SLIP", "SPC", "STE", "STOP", "TRLR", "UNIT"
                                actualUnit = splitUnitArr(1)
                                actualNum = splitRWordArr(1)
                                streetAddress = splitUnitArr(0)
                            Case Else ' "BSMT", "FRNT", "LBBY", "LOWR", "OFC", "PH", "REAR", "RM", "SIDE", "UPPR" "FRNT", "LOWR",
                                Dim secondSplitArr() As String
                                secondSplitArr = RWordTrim(splitUnitArr(0))
                                ' Gaithersburg database doesn't have Rm 1, etc. so drop last two words
                                ' actualNum = secondSplitArr(1) & " " & splitUnitArr(1) & " " & splitRWordArr(1)
                                actualNum = secondSplitArr(1)
                                Dim thirdSplitArr() As String
                                thirdSplitArr = RWordTrim(secondSplitArr(0))
                                actualUnit = thirdSplitArr(1)
                                streetAddress = thirdSplitArr(0)
                        End Select
                        validatedAddress.setAddressField addressKey.unitType, actualUnit
                        validatedAddress.setAddressField addressKey.unitNum, actualNum
                        validatedAddress.setAddressField addressKey.unitWithNum, _
                                                         validatedAddress.getAddressField(addressKey.unitType) & " " & _
                                                         validatedAddress.getAddressField(addressKey.unitNum)
                    Else
                        streetAddress = splitUnitArr(0)
                    End If
            End Select
        End If
        
        validatedAddress.setAddressField addressKey.streetAddress, streetAddress
    Else
        ' sometimes uspsData object is not populated e.g. just "501 Frederick Ave"
        ' unable to find an example where city and state and zip are given but uspsData does not populate
        Dim streetNum As String
        Dim route As String ' prefix + street name + type + postfix

        Dim component As Variant
        For Each component In jsonResult.item("result").item("address").item("addressComponents")
            If component.item("componentType") = "street_number" Then
                streetNum = component.item("componentName").item("text")
            ElseIf component.item("componentType") = "route" Then
                 route = component.item("componentName").item("text")
            ElseIf component.item("componentType") = "subpremise" Then
                validatedAddress.setAddressField addressKey.unitWithNum, _
                                                 component.item("componentName").item("text")
            ElseIf component.item("componentType") = "postal_code" Then
                validatedAddress.setAddressField addressKey.zip, _
                                                 component.item("componentName").item("text")
            End If
        Next component

        validatedAddress.setAddressField addressKey.streetAddress, streetNum & " " & route
    End If

    validatedAddress.setGeoField geoKey.minLongitude, jsonResult.item("result").item("geocode") _
                                                      .item("bounds").item("low").item("longitude")
    validatedAddress.setGeoField geoKey.maxLongitude, jsonResult.item("result").item("geocode") _
                                                      .item("bounds").item("high").item("longitude")
    validatedAddress.setGeoField geoKey.minLatitude, jsonResult.item("result").item("geocode") _
                                                     .item("bounds").item("low").item("latitude")
    validatedAddress.setGeoField geoKey.maxLatitude, jsonResult.item("result").item("geocode") _
                                                     .item("bounds").item("high").item("latitude")
    
    Set parseGoogleValidation = validatedAddress
    Exit Function

JsonError:
    Dim errorDetails As String
    errorDetails = "Error " & err.Number & ": " & err.Description & vbCrLf & JsonConverter.ConvertToJson(jsonResult)
    err.Raise 513, Description:=errorDetails
End Function

'@Description("Executes REST query on Gaithersburg ARCGIS to see if address envelope intersects Gaithersburg boundaries. Raises 513 if query fails")
Public Function possibleInGburgQuery(ByVal minLongitude As Double, ByVal minLatitude As Double, _
                                     ByVal maxLongitude As Double, ByVal maxLatitude As Double) As Boolean
    Dim queryString As String
    queryString = "https://maps.gaithersburgmd.gov/arcgis/rest/services/layers/basicLayers/MapServer/17/query?" & _
        "f=json&" & "returnGeometry=false&" & _
        "outFields=OBJECTID&" & _
        "where=1%3D1&" & _
        "geometryType=esriGeometryEnvelope&" & "inSR=4326&" & "spatialRel=esriSpatialRelIntersects&" & _
        "geometry=" & minLongitude & "%2C" & minLatitude & "%2C" & maxLongitude & "%2C" & maxLatitude
    
    Dim jsonResult As Scripting.Dictionary
    Set jsonResult = sendQuery("GET", queryString, "application/x-www-form-urlencoded", vbNullString)
    
    If featureCount(jsonResult) = -1 Then
        err.Raise 513
    Else
        possibleInGburgQuery = featureCount(jsonResult) <> 0
    End If
End Function
