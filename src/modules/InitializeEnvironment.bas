Attribute VB_Name = "modInitializeEnvironment"
' Creates the Demand, Production and Reconciliation Report sheets.
Option Explicit

Public Const REPORT_SHEET_NAME As String = "Reconciliation Report"

' Global collections for demand and production rows
Dim DemandList As Collection
Dim ProductionList As Collection
Dim wsReport As Worksheet

Sub InitializeEnvironment()
    On Error GoTo ErrorHandler

    ' Define sheets
    Dim wsDemand As Worksheet, wsProduction As Worksheet
    Set wsDemand = GetOrCreateSheet("Demand")
    Set wsProduction = GetOrCreateSheet("Production")
    Set wsReport = PrepareReconciliationWorksheet()

    ' Initialize global collections
    Set DemandList = New Collection
    Set ProductionList = New Collection

    MsgBox "Environment successfully initialized. Sheets and global variables are ready.", vbInformation
    Exit Sub

ErrorHandler:
    MsgBox "Error during initialization: " & Err.Description, vbCritical
End Sub

Function FindWorksheet(sheetName As String) As Worksheet
    ' Returns the worksheet with this name, or Nothing if there is none
    On Error Resume Next
    Set FindWorksheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
End Function

Function GetOrCreateSheet(sheetName As String) As Worksheet
    ' Check if a sheet exists; create it if it does not
    Dim ws As Worksheet
    Set ws = FindWorksheet(sheetName)

    If ws Is Nothing Then
        ' Sheet does not exist; create it
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = sheetName
        Call InitializeDefaultHeaders(ws, sheetName)
    End If
    Set GetOrCreateSheet = ws
End Function

Sub InitializeDefaultHeaders(ws As Worksheet, sheetType As String)
    ' Add default headers to new sheets based on their type
    Select Case sheetType
        Case "Demand"
            ws.Range("A1:C1").Value = Array("Demand ID", "Quantity", "Due Date")
        Case "Production"
            ws.Range("A1:C1").Value = Array("Production ID", "Quantity", "Completion Date")
    End Select
    ws.Rows(1).Font.Bold = True
    ws.Columns("A:C").AutoFit
End Sub

Function PrepareReconciliationWorksheet() As Worksheet
    ' Reuses the reconciliation worksheet if it exists (clearing it), otherwise
    ' creates it, then writes the report headers. Shared with MatchProductionToDemand.
    Dim ws As Worksheet
    Set ws = FindWorksheet(REPORT_SHEET_NAME)

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = REPORT_SHEET_NAME
    Else
        ws.Cells.Clear
    End If

    ws.Range("A1:E1").Value = Array("Demand ID", "Demand Quantity", "Fulfillment Quantity", "Production ID", "Production Quantity")
    ws.Rows(1).Font.Bold = True
    ws.Columns("A:E").AutoFit
    Set PrepareReconciliationWorksheet = ws
End Function
