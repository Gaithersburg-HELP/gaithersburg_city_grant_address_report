Attribute VB_Name = "Totals"
'@Folder "City_Grant_Address_Report.src.totals"
Option Explicit

'@Description("Takes a ordered collection of Totals objects, calls count() on each on NonRx records, returns a collection of TotalOutputs in the same order")
Public Function computeNonRxTotals(ByVal totals As Collection, ByVal addresses As AddressTuples) As Collection
    Dim appStatus As Variant
    If Application.StatusBar = False Then appStatus = False Else appStatus = Application.StatusBar
    
    SortRecord PasteRecordsSheet
    
    Dim recordRng As Range
    Set recordRng = getDataRng(PasteRecordsSheet)
    
    Dim i As Long
    i = 1
    Do While i <= recordRng.rows.count - 1
        Dim total As total
        Dim record As NonRxTuple
        Set record = New NonRxTuple
        
        record.errors = recordRng.Cells(i, 1).Value
        record.visitDate = CDate(recordRng.Cells(i, 2).Value)
        record.service = recordRng.Cells(i, 3).Value
        record.Tuple_ID = recordRng.Cells(i, getRecordIDCol()).Value
        record.firstName = recordRng.Cells(i, 5).Value
        record.lastName = recordRng.Cells(i, 6).Value
        record.householdTotal = recordRng.Cells(i, 12).Value
        record.zeroToOneTotal = recordRng.Cells(i, 13).Value
        record.oneToSeventeenTotal = recordRng.Cells(i, 14).Value
        record.eighteenPlusTotal = recordRng.Cells(i, 15).Value
        
        For Each total In totals
            total.count record, addresses
        Next
        
        Application.StatusBar = "Totaling record " & i & " of " & recordRng.rows.count
        i = i + 1
        DoEvents
    Loop
    
    Dim outputCol As Collection
    Set outputCol = New Collection

    For Each total In totals
        outputCol.add total.getOutput()
    Next
    
    Set computeNonRxTotals = outputCol
    Application.StatusBar = appStatus
End Function

Public Sub addTotalToCol(ByVal totalName As String, ByVal col As Collection)
    Dim totals As total
    ' VBA does not support reflection / creating an object from a string :(
    Select Case totalName
        Case "CityFoodTotals"
            Set totals = New CityFoodTotals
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
        Case "CountyFoodTotals"
            Set totals = New CountyFoodTotals
            col.add totals
        Case "NonRxReportTotals"
            Set totals = New NonRxReportTotals
            col.add totals
        Case "RxReportTotals"
            Set totals = New RxReportTotals
            col.add totals
        Case "RxAsstTotals"
            Set totals = New RxAsstTotals
            col.add totals
        Case "RxExamTotals"
            Set totals = New RxExamTotals
            col.add totals
        Case "RxGlassTotals"
            Set totals = New RxGlassTotals
            col.add totals
        Case "RxMedTotals"
            Set totals = New RxMedTotals
            col.add totals
    End Select
End Sub

Public Sub writeOutputCol(ByVal outputCol As Collection)
    Dim output As TotalOutput
    For Each output In outputCol
        output.writeOutput
    Next
    
    SortReports
End Sub

Public Sub computeAndWriteNonRxTotals(Optional ByVal addresses As AddressTuples)
    If addresses Is Nothing Then
        Set addresses = loadAddresses()
    End If
    
    Dim totalCol As Collection
    Set totalCol = New Collection
    
    addTotalToCol "CityFoodTotals", totalCol
    addTotalToCol "CityInfantTotals", totalCol
    addTotalToCol "CitySenecaPantryTotals", totalCol
    addTotalToCol "CitySenecaDeliveryTotals", totalCol
    addTotalToCol "CitySenecaDistTotals", totalCol
    addTotalToCol "CitySenecaFoodTotals", totalCol
    addTotalToCol "CountyFoodTotals", totalCol
    addTotalToCol "NonRxReportTotals", totalCol
    
    
    Dim outputCol As Collection
    Set outputCol = computeNonRxTotals(totalCol, addresses)
    
    getDataRng(NonRxTotalsSheet).ClearContents
    getDataRng(NonRxReportSheet).ClearContents

    writeOutputCol outputCol
End Sub

'@Description("Takes a ordered collection of Totals objects, calls count() on each on Rx records, returns a collection of TotalOutputs in the same order")
Public Function computeRxTotals(ByVal totals As Collection, ByVal addresses As AddressTuples) As Collection
    Dim appStatus As Variant
    If Application.StatusBar = False Then appStatus = False Else appStatus = Application.StatusBar

    SortRecord PasteRxSheet

    Dim recordRng As Range
    Set recordRng = getDataRng(PasteRxSheet)

    Dim i As Long
    i = 1
    Do While i <= recordRng.rows.count - 1
        Dim total As total
        Dim record As RxTuple
        Set record = New RxTuple

        ' Rx sheet columns: 1 errors, 2 visit date, 3 guest ID, then Rx guest name/med/cost groups
        record.Tuple_ID = recordRng.Cells(i, 3).Value

        For Each total In totals
            total.count record, addresses
        Next

        Application.StatusBar = "Totaling Rx record " & i & " of " & recordRng.rows.count
        i = i + 1
        DoEvents
    Loop

    Dim outputCol As Collection
    Set outputCol = New Collection

    For Each total In totals
        outputCol.add total.getOutput()
    Next

    Set computeRxTotals = outputCol
    Application.StatusBar = appStatus
End Function

Public Sub computeAndWriteRxTotals(Optional ByVal addresses As AddressTuples)
    If addresses Is Nothing Then
        Set addresses = loadAddresses()
    End If

    Dim totalCol As Collection
    Set totalCol = New Collection

    addTotalToCol "RxMedTotals", totalCol
    addTotalToCol "RxExamTotals", totalCol
    addTotalToCol "RxGlassTotals", totalCol
    addTotalToCol "RxAsstTotals", totalCol
    addTotalToCol "RxReportTotals", totalCol

    Dim outputCol As Collection
    Set outputCol = computeRxTotals(totalCol, addresses)

    getDataRng(RxTotalsSheet).ClearContents
    getDataRng(RxReportSheet).ClearContents

    writeOutputCol outputCol
End Sub
