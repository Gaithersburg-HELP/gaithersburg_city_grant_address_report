Attribute VB_Name = "LookupUnitTest"
'@TestModule
'@Folder "City_Grant_Address_Report.test"

Option Explicit
Option Private Module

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
    
    Dim validatedAddress As Scripting.Dictionary
    Set validatedAddress = Lookup.parseGoogleValidation(googleResponse(validGeocode, validUspsData))
    
    Assert.isTrue validatedAddress.Item(addressKey.Full) = "123 TEST ST", "Full address incorrect"
    Assert.isTrue validatedAddress.Item(addressKey.streetAddress) = "123 TEST ST", "Street address incorrect"
    Assert.isTrue validatedAddress.Item(addressKey.unitWithNum) = vbNullString, "Unit incorrect"
    Assert.isTrue validatedAddress.Item(addressKey.zip) = "20877", "Zip incorrect"
    Assert.isTrue validatedAddress.Item(addressKey.minLongitude) = -77.2, "Min longitude incorrect"
    Assert.isTrue validatedAddress.Item(addressKey.maxLongitude) = -77.19, "Max longitude incorrect"
    Assert.isTrue validatedAddress.Item(addressKey.minLatitude) = 39.14, "Min latitude incorrect"
    Assert.isTrue validatedAddress.Item(addressKey.maxLatitude) = 39.15, "Max latitude incorrect"
    Fakes.MsgBox.Verify.Never "MsgBox was shown for a valid response"
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
End Sub

'@TestMethod
Public Sub TestParseGoogleMissingBounds() ' Issue #6
    On Error GoTo TestFail
    Fakes.MsgBox.Returns vbOK
    
    Dim validatedAddress As Scripting.Dictionary
    Set validatedAddress = Lookup.parseGoogleValidation(googleResponse("{}", validUspsData))
    
    Assert.IsNothing validatedAddress, "Did not return Nothing for a response with no geocode bounds"
    Fakes.MsgBox.Verify.Once "User was not told about the parse error exactly once"
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
End Sub

'@TestMethod
Public Sub TestParseGoogleMissingUspsAddress() ' Issue #6
    On Error GoTo TestFail
    Fakes.MsgBox.Returns vbOK
    
    ' Google does not guarantee that uspsData is fully populated
    Dim validatedAddress As Scripting.Dictionary
    Set validatedAddress = Lookup.parseGoogleValidation(googleResponse(validGeocode, "{""errorMessage"":""test""}"))
    
    Assert.IsNothing validatedAddress, "Did not return Nothing for a response with no USPS standardized address"
    Fakes.MsgBox.Verify.Once "User was not told about the parse error exactly once"
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
End Sub
