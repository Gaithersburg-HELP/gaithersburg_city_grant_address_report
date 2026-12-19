Attribute VB_Name = "Totals"
'@Folder "City_Grant_Address_Report.src.totals"
Option Explicit

'@Description("Takes a ordered collection of Totals objects, calls count() on each on NonRx records, returns a collection of TotalOutputs in the same order")
Public Function computeNonRxTotals(ByVal totals As Collection, ByVal addresses As Tuples) As Collection
    Dim outputCol As Collection
    Set outputCol = New Collection
    Dim rows As TotalOutputRows
    Set rows = New TotalOutputRows
    Dim row As TotalOutputRow
    Set row = New TotalOutputRow
    
    Dim total As total
    For Each total In totals
        'total.count()
    Next
    
    For Each total In totals
        outputCol.add total.getOutput()
    Next
    
    Set computeNonRxTotals = outputCol
End Function

Public Sub addTotalToCol(ByVal totalName As String, ByVal col As Collection)
    Dim totals As total
    ' VBA does not support reflection / creating an object from a string :(
    Select Case totalName
        Case "CityFoodTotals"
            Set totals = New cityFoodTotals
            col.add totals
        Case "CityInfantTotals"
            Set totals = New CityInfantTotals
            col.add totals
        Case "CitySenecaDeliveryTotals"
            Set totals = New CitySenecaDeliveryTotals
            col.add totals
        Case "CitySenecaDistTotals"
            Set totals = New CitySenecaDistTotals
            col.add totals
        Case "CitySenecaFoodTotals"
            Set totals = New CitySenecaFoodTotals
            col.add totals
        Case "CitySenecaPantryTotals"
            Set totals = New CitySenecaPantryTotals
            col.add totals
        Case "CityVisitTotals"
            Set totals = New CityVisitTotals
            col.add totals
        Case "CountyFoodTotals"
            Set totals = New CountyFoodTotals
            col.add totals
        Case "NonRxReportTotals"
            Set totals = New NonRxReportTotals
            col.add totals
        Case "RxReportTotals"
            Set totals = New RxReportTotals
            col.add totals
        Case "RxTotals"
            Set totals = New RxTotals
            col.add totals
    End Select
End Sub

Public Sub computeAndWriteNonRxTotals(Optional ByVal addresses As Tuples)
    If addresses Is Nothing Then
        addresses = loadAddresses()
    End If
    
    Dim totalCol As Collection
    Set totalCol = New Collection
    
    addTotalToCol "CityFoodTotals", totalCol
    
    'TODO ...
    
    Dim outputCol As Collection
    Set outputCol = computeNonRxTotals(totalCol, addresses)
    
    Dim output As TotalOutput
    For Each output In outputCol
        output.writeOutput
    Next
End Sub

Public Sub computeAndWriteRxTotals()

End Sub
