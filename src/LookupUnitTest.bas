Attribute VB_Name = "LookupUnitTest"
'@IgnoreModule FunctionReturnValueDiscarded
'@TestModule
'@Folder("City_Grant_Address_Report.test")
Option Explicit

Private Assert As Object
Private Fakes As Object

' Minimal Google Address Validation response parts, with only the fields parseGoogleValidation reads
Private Const validGeocode As String = "{""bounds"":{""low"":{""latitude"":39.14,""longitude"":-77.2}," & _
                                       """high"":{""latitude"":39.15,""longitude"":-77.19}}}"
Private Const validUspsData As String = "{""standardizedAddress"":{""firstAddressLine"":""123 TEST ST""," & _
                                        """zipCode"":""20877""},""dpvConfirmation"":""Y""}"

'@ModuleInitialize
Private Sub ModuleInitialize()
    'this method runs once per module.
    Set Assert = CreateObject("Rubberduck.AssertClass")
    Set Fakes = CreateObject("Rubberduck.FakesProvider")
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
    'this method runs once per module.
    Set Assert = Nothing
    Set Fakes = Nothing
End Sub

' Returns JSON dictionary in the shape sendQuery returns for a Google Address Validation response
Private Function googleResponse(ByVal geocode As String, ByVal uspsData As String) As Scripting.Dictionary
    Set googleResponse = JsonConverter.ParseJson( _
        "{""result"":{""verdict"":{""validationGranularity"":""PREMISE""}," & _
        """geocode"":" & geocode & ",""uspsData"":" & uspsData & "}}")
End Function

'@TestMethod
Public Sub TestParseGoogleValidResponse()
    On Error GoTo TestFail
    Fakes.MsgBox.Returns vbOK
    
    Dim validatedAddress As Address
    Set validatedAddress = Lookup.parseGoogleValidation(googleResponse(validGeocode, validUspsData))
    
    Assert.isTrue validatedAddress.getAddressField(addressKey.Full) = "123 TEST ST", "Full address incorrect"
    Assert.isTrue validatedAddress.getAddressField(addressKey.streetAddress) = "123 TEST ST", "Street address incorrect"
    Assert.isTrue validatedAddress.getAddressField(addressKey.unitWithNum) = vbNullString, "Unit incorrect"
    Assert.isTrue validatedAddress.getAddressField(addressKey.zip) = "20877", "Zip incorrect"
    Assert.isTrue validatedAddress.getGeoField(geoKey.minLongitude) = -77.2, "Min longitude incorrect"
    Assert.isTrue validatedAddress.getGeoField(geoKey.maxLongitude) = -77.19, "Max longitude incorrect"
    Assert.isTrue validatedAddress.getGeoField(geoKey.minLatitude) = 39.14, "Min latitude incorrect"
    Assert.isTrue validatedAddress.getGeoField(geoKey.maxLatitude) = 39.15, "Max latitude incorrect"
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & err.Number & " - " & err.Description
End Sub

'@TestMethod
Public Sub TestParseGoogleMissingBounds() ' Issue #6
    On Error GoTo Expect513
    
    Dim validatedAddress As Address
    Set validatedAddress = Lookup.parseGoogleValidation(googleResponse("{}", validUspsData))
    
    Assert.IsNothing validatedAddress, "Did not return Nothing for a response with no geocode bounds"
    Fakes.MsgBox.Verify.Once "User was not told about the parse error exactly once"
    
    Exit Sub
Expect513:
    If err.Number <> 513 Then
        Assert.Fail "Test raised an error: #" & err.Number & " - " & err.Description
    Else
        Assert.AreEqual err.Description, _
                        "Error 424: Object required" & vbCrLf & _
                        "{""result"":{""verdict"":{""validationGranularity"":""PREMISE""},""geocode"":{},""uspsData"":{""standardizedAddress"":{""firstAddressLine"":""123 TEST ST"",""zipCode"":""20877""},""dpvConfirmation"":""Y""}}}"
    End If
End Sub

'@TestMethod
Public Sub TestParseGoogleMissingUspsAddress() ' Issue #6
    On Error GoTo Expect513
    
    ' Google does not guarantee that uspsData is fully populated
    Dim validatedAddress As Address
    Set validatedAddress = Lookup.parseGoogleValidation(googleResponse(validGeocode, "{""errorMessage"":""test""}"))
    
    Exit Sub
Expect513:
    If err.Number <> 513 Then
        Assert.Fail "Test raised an error: #" & err.Number & " - " & err.Description
    Else
        Assert.AreEqual err.Description, _
                        "Error 424: Object required" & vbCrLf & _
                        "{""result"":{""verdict"":{""validationGranularity"":""PREMISE""},""geocode"":{""bounds"":{""low"":{""latitude"":39.14,""longitude"":-77.2},""high"":{""latitude"":39.15,""longitude"":-77.19}}},""uspsData"":{""errorMessage"":""test""}}}"
    End If
End Sub

'@TestMethod
Public Sub TestFeatureCount()
    On Error GoTo TestFail
    
    Assert.isTrue Lookup.featureCount(JsonConverter.ParseJson("{""features"":[]}")) = 0, "Count incorrect for no features"
    Assert.isTrue Lookup.featureCount(JsonConverter.ParseJson( _
        "{""features"":[{""attributes"":{""OBJECTID"":1}},{""attributes"":{""OBJECTID"":2}}]}")) = 2, _
        "Count incorrect for two features"
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & err.Number & " - " & err.Description
End Sub

'@TestMethod
Public Sub TestFeatureCountNoResponse()
    On Error GoTo TestFail
    
    ' sendQuery returns Nothing if the request fails
    Assert.isTrue Lookup.featureCount(Nothing) = -1, "Count incorrect for no response"
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & err.Number & " - " & err.Description
End Sub

'@TestMethod
Public Sub TestFeatureCountArcGISError()
    On Error GoTo TestFail
    
    ' ArcGIS reports a failed query with HTTP 200 and an error object instead of features
    Assert.isTrue Lookup.featureCount(JsonConverter.ParseJson( _
        "{""error"":{""code"":400,""message"":""Unable to complete operation."",""details"":[]}}")) = -1, _
        "Count incorrect for ArcGIS error"
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & err.Number & " - " & err.Description
End Sub

