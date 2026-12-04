Attribute VB_Name = "OrderWorkflowDemo"
Option Explicit

' Portfolio demo only. All data are synthetic.
' No SAP connection, network requests, or actual order placement.

Public Sub SetupDemoData()
    Dim ws As Worksheet
    Dim i As Long
    Set ws = GetOrCreateSheet("Orders")
    ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("OrderID", "ProductID", "Quantity", "RequestedBy")

    For i = 1 To 40
        ws.Cells(i + 1, 1).Value = "DEMO-" & Format$(i, "000")
        ws.Cells(i + 1, 2).Value = "SKU-" & Format$(((i - 1) Mod 8) + 1, "000")
        ws.Cells(i + 1, 3).Value = ((i - 1) Mod 5) + 1
        ws.Cells(i + 1, 4).Value = "Fictional Team " & (((i - 1) Mod 3) + 1)
    Next i

    ' Three deliberate exception cases for transparent testing.
    ws.Cells(8, 2).ClearContents             ' Missing product identifier (row 8)
    ws.Cells(16, 3).Value = 0                ' Non-positive quantity (row 16)
    ws.Cells(25, 1).Value = "DEMO-023"       ' Duplicate ID (row 25)

    FormatSheet ws, 4
    MsgBox "40 synthetic orders generated. Next run ValidateAndSummarise.", vbInformation
End Sub

Public Sub ValidateAndSummarise()
    Dim inputWs As Worksheet, reviewWs As Worksheet, summaryWs As Worksheet
    Dim lastRow As Long, r As Long, outRow As Long
    Dim orderId As String, productId As String, quantityValue As Variant
    Dim reason As String, status As String
    Dim seen As Object
    Dim readyCount As Long, reviewCount As Long

    If Not SheetExists("Orders") Then
        MsgBox "Run SetupDemoData first.", vbExclamation
        Exit Sub
    End If

    Set inputWs = ThisWorkbook.Worksheets("Orders")
    Set reviewWs = GetOrCreateSheet("Validation")
    Set summaryWs = GetOrCreateSheet("Summary")
    reviewWs.Cells.Clear
    summaryWs.Cells.Clear

    reviewWs.Range("A1:F1").Value = Array("OrderID", "ProductID", "Quantity", _
                                          "RequestedBy", "Status", "Reason")
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    lastRow = inputWs.Cells(inputWs.Rows.Count, "A").End(xlUp).Row

    For r = 2 To lastRow
        reason = ""
        orderId = Trim$(CStr(inputWs.Cells(r, 1).Value))
        productId = Trim$(CStr(inputWs.Cells(r, 2).Value))
        quantityValue = inputWs.Cells(r, 3).Value

        If Len(orderId) = 0 Then AddReason reason, "Missing order ID"
        If Len(productId) = 0 Then AddReason reason, "Missing product ID"

        If Not IsNumeric(quantityValue) Then
            AddReason reason, "Quantity must be numeric"
        ElseIf CDbl(quantityValue) <= 0 Then
            AddReason reason, "Quantity must be positive"
        ElseIf CDbl(quantityValue) <> Fix(CDbl(quantityValue)) Then
            AddReason reason, "Quantity must be a whole number"
        End If

        If Len(orderId) > 0 Then
            If seen.Exists(orderId) Then
                AddReason reason, "Duplicate order ID"
            Else
                seen.Add orderId, True
            End If
        End If

        If Len(reason) = 0 Then
            status = "READY"
            readyCount = readyCount + 1
            reason = "Passed demo checks"
        Else
            status = "REVIEW"
            reviewCount = reviewCount + 1
        End If

        outRow = r
        reviewWs.Cells(outRow, 1).Resize(1, 4).Value = _
            inputWs.Cells(r, 1).Resize(1, 4).Value
        reviewWs.Cells(outRow, 5).Value = status
        reviewWs.Cells(outRow, 6).Value = reason
    Next r

    summaryWs.Range("A1:B1").Value = Array("Metric", "Value")
    summaryWs.Range("A2:B2").Value = Array("Input rows", Application.Max(0, lastRow - 1))
    summaryWs.Range("A3:B3").Value = Array("READY", readyCount)
    summaryWs.Range("A4:B4").Value = Array("REVIEW", reviewCount)
    summaryWs.Range("A6:B6").Value = Array("Important", "No orders were submitted")
    FormatSheet reviewWs, 6
    FormatSheet summaryWs, 2

    MsgBox readyCount & " READY; " & reviewCount & " REVIEW." & vbCrLf & _
           "This demo does not submit orders.", vbInformation
End Sub

Private Sub AddReason(ByRef reason As String, ByVal newReason As String)
    If Len(reason) > 0 Then reason = reason & "; "
    reason = reason & newReason
End Sub

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function

Private Function GetOrCreateSheet(ByVal sheetName As String) As Worksheet
    If SheetExists(sheetName) Then
        Set GetOrCreateSheet = ThisWorkbook.Worksheets(sheetName)
    Else
        Set GetOrCreateSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetOrCreateSheet.Name = sheetName
    End If
End Function

Private Sub FormatSheet(ByVal ws As Worksheet, ByVal columnCount As Long)
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, columnCount))
        .Font.Bold = True
        .Interior.Color = RGB(221, 231, 242)
    End With
    ws.Columns("A:" & Split(ws.Cells(1, columnCount).Address(False, False), "1")(0)).AutoFit
End Sub
