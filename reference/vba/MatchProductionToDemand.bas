Attribute VB_Name = "modMatchProductionToDemand"
' FIFO allocation of production lots to demand rows, with a reconciliation report.
Option Explicit

Sub MatchProductionToDemand()
    ' Define variables
    Dim wsDemand As Worksheet, wsProduction As Worksheet, wsReport As Worksheet
    Dim lastRowDemand As Long, lastRowProduction As Long
    Dim rngDemand As Range, rngProduction As Range
    Dim reportNextRow As Long
    Dim d As Long, p As Long

    ' Set worksheets (both must exist; InitializeEnvironment creates them)
    Set wsDemand = FindWorksheet("Demand")
    Set wsProduction = FindWorksheet("Production")
    If wsDemand Is Nothing Or wsProduction Is Nothing Then
        MsgBox "The Demand and Production sheets are required. Run InitializeEnvironment first.", vbExclamation
        Exit Sub
    End If

    ' Get last rows to determine ranges
    lastRowDemand = wsDemand.Cells(wsDemand.Rows.Count, "A").End(xlUp).Row
    lastRowProduction = wsProduction.Cells(wsProduction.Rows.Count, "A").End(xlUp).Row

    ' Without data rows the ranges below would be A2:D1, which Excel reads as A1:D2
    If lastRowDemand < 2 Or lastRowProduction < 2 Then
        MsgBox "No demand or production rows to match (data starts on row 2).", vbExclamation
        Exit Sub
    End If

    ' Reuse (and clear) or create the report sheet
    Set wsReport = PrepareReconciliationWorksheet()
    reportNextRow = 2

    ' Define ranges for Demand and Production data
    Set rngDemand = wsDemand.Range("A2:D" & lastRowDemand) ' Assuming columns: A=ID, B=Quantity, C=Date, D=Matched Production ID
    Set rngProduction = wsProduction.Range("A2:D" & lastRowProduction) ' Assuming columns: A=ID, B=Quantity, C=Date, D=Remaining Quantity

    ' Sort Demand by Due Date (FIFO)
    rngDemand.Sort Key1:=wsDemand.Columns("C"), Order1:=xlAscending, Header:=xlNo

    ' Sort Production by Completion Date (FIFO)
    rngProduction.Sort Key1:=wsProduction.Columns("C"), Order1:=xlAscending, Header:=xlNo

    ' Remaining quantity and contributing production IDs for each demand row.
    ' Rows already marked matched (column D filled) by an earlier run are skipped.
    Dim demandRemaining() As Double
    Dim demandLots() As String
    ReDim demandRemaining(2 To lastRowDemand)
    ReDim demandLots(2 To lastRowDemand)
    For d = 2 To lastRowDemand
        If wsDemand.Cells(d, 4).Value <> "" Then
            demandRemaining(d) = 0
        Else
            demandRemaining(d) = wsDemand.Cells(d, 2).Value
        End If
    Next d

    ' Match Production to Demand (FIFO logic)
    Dim prodId As String
    Dim prodQuantity As Double
    Dim prodRemaining As Double
    Dim prodDate As Date
    Dim demandDate As Date
    Dim fulfillment As Double

    For p = 2 To lastRowProduction
        ' Get production data
        prodId = wsProduction.Cells(p, 1).Value
        prodQuantity = wsProduction.Cells(p, 2).Value
        prodDate = wsProduction.Cells(p, 3).Value
        prodRemaining = prodQuantity

        ' Keep allocating this lot across demand rows until it is used up
        For d = 2 To lastRowDemand
            If prodRemaining <= 0 Then Exit For

            demandDate = wsDemand.Cells(d, 3).Value

            ' Only open demand that is due on or after the lot's completion date
            If demandRemaining(d) > 0 And prodDate <= demandDate Then
                fulfillment = WorksheetFunction.Min(prodRemaining, demandRemaining(d))

                demandRemaining(d) = demandRemaining(d) - fulfillment
                prodRemaining = prodRemaining - fulfillment

                If demandLots(d) = "" Then
                    demandLots(d) = prodId
                Else
                    demandLots(d) = demandLots(d) & ", " & prodId
                End If

                ' Add to reconciliation report
                wsReport.Cells(reportNextRow, 1).Value = wsDemand.Cells(d, 1).Value
                wsReport.Cells(reportNextRow, 2).Value = wsDemand.Cells(d, 2).Value
                wsReport.Cells(reportNextRow, 3).Value = fulfillment
                wsReport.Cells(reportNextRow, 4).Value = prodId
                wsReport.Cells(reportNextRow, 5).Value = prodQuantity
                reportNextRow = reportNextRow + 1

                ' Mark the demand row matched only once it is fully met
                If demandRemaining(d) <= 0 Then
                    wsDemand.Cells(d, 4).Value = demandLots(d) ' Matched production ID(s)
                    wsDemand.Range(wsDemand.Cells(d, 1), wsDemand.Cells(d, 4)).Interior.Color = RGB(144, 238, 144) ' Highlight row in green
                End If
            End If
        Next d

        ' Update remaining production quantity
        wsProduction.Cells(p, 4).Value = prodRemaining
    Next p

    ' Format reconciliation report
    With wsReport
        .Columns("A:E").AutoFit
        .Rows(1).Font.Bold = True
    End With

    MsgBox "Production-to-demand matching completed and reconciliation report generated.", vbInformation

End Sub
