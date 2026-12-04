Attribute VB_Name = "OrderWorkflowDemo"
Option Explicit

' Independent portfolio demonstration. Uses fictional data only.
' No SAP connection and no real purchase orders are created.
' Demo assumption: at most five DIFFERENT item numbers per PO.
Private Const MAX_ITEMS_PER_PO As Long = 5

' Generates any user-selected number of synthetic item lines.
' PO groups deliberately have different sizes: 1, 3, 5, 2, 4, ...
Public Sub SetupDemoData()
    Dim answer As String
    Dim lineCount As Long
    Dim i As Long, poIndex As Long, usedInPO As Long
    Dim groupSizes As Variant, targetSize As Long
    Dim data() As Variant
    Dim ws As Worksheet

    answer = InputBox("How many fictional item lines? (e.g. 20, 60 or 100)", _
                      "Synthetic PO demo", "20")
    If Len(answer) = 0 Then Exit Sub

    If Not IsNumeric(answer) Then
        MsgBox "Enter a whole number between 1 and 10000.", vbExclamation
        Exit Sub
    End If
    If CDbl(answer) < 1 Or CDbl(answer) > 10000 Then
        MsgBox "Enter a number between 1 and 10000.", vbExclamation
        Exit Sub
    End If
    If CDbl(answer) <> Fix(CDbl(answer)) Then
        MsgBox "Enter a whole number.", vbExclamation
        Exit Sub
    End If
    lineCount = CLng(answer)

    Set ws = GetOrCreateSheet("Orders")
    ws.Cells.Clear
    ws.Range("A1:E1").Value = Array("Varenr", "Kvantitet", "POL", "POD", "PO_No")
    ws.Columns("A").NumberFormat = "@"
    ws.Columns("E").NumberFormat = "@"

    ReDim data(1 To lineCount, 1 To 5)
    groupSizes = Array(1, 3, 5, 2, 4)
    poIndex = 1
    usedInPO = 0
    targetSize = CLng(groupSizes(0))

    For i = 1 To lineCount
        If usedInPO = targetSize Then
            poIndex = poIndex + 1
            usedInPO = 0
            targetSize = CLng(groupSizes((poIndex - 1) Mod 5))
        End If

        data(i, 1) = "SKU-" & Format$(i, "0000")
        data(i, 2) = ((i - 1) Mod 12) + 1
        data(i, 3) = "Shanghai"  ' Fictional example; not a real route
        data(i, 4) = "Aarhus"
        data(i, 5) = "PO-" & Format$(poIndex, "0000")
        usedInPO = usedInPO + 1
    Next i

    ws.Range("A2").Resize(lineCount, 5).Value = data
    FormatHeader ws, 1, 5
    If SheetExists("Validation") Then ThisWorkbook.Worksheets("Validation").Cells.Clear
    If SheetExists("PO_Summary") Then ThisWorkbook.Worksheets("PO_Summary").Cells.Clear

    MsgBox lineCount & " synthetic item lines created." & vbCrLf & _
           "You may edit/add lines and PO assignments before validating.", vbInformation
End Sub

' Reads all populated rows across the FIVE input columns, independent of row count.
' Fully blank rows are ignored, but incomplete / invalid rows are flagged.
Public Sub ValidateAndSummarise()
    Dim ws As Worksheet, validationWs As Worksheet, summaryWs As Worksheet
    Dim data As Variant
    Dim lastRow As Long, rowIndex As Long, colIndex As Long
    Dim outRow As Long, processed As Long, readyCount As Long, reviewCount As Long
    Dim itemNo As String, pol As String, pod As String, poNo As String
    Dim qty As Variant, reason As String, status As String
    Dim qtyNumber As Double, skuSet As Object
    Dim groupedItems As Object, groupedQty As Object, groupedCounts As Object
    Dim poKey As Variant, summaryRow As Long

    If Not SheetExists("Orders") Then
        MsgBox "Create or import data into an Orders sheet first.", vbExclamation
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets("Orders")
    lastRow = LastInputRow(ws)
    If lastRow < 2 Then
        MsgBox "No input rows found in columns A:E.", vbExclamation
        Exit Sub
    End If

    data = ws.Range("A2:E" & lastRow).Value2

    Set validationWs = GetOrCreateSheet("Validation")
    Set summaryWs = GetOrCreateSheet("PO_Summary")
    validationWs.Cells.Clear
    summaryWs.Cells.Clear
    validationWs.Range("A1:H1").Value = Array("SourceRow", "Varenr", "Kvantitet", _
        "POL", "POD", "PO_No", "Status", "Reason")

    Set groupedItems = CreateObject("Scripting.Dictionary")
    Set groupedQty = CreateObject("Scripting.Dictionary")
    Set groupedCounts = CreateObject("Scripting.Dictionary")
    groupedItems.CompareMode = vbTextCompare
    groupedQty.CompareMode = vbTextCompare
    groupedCounts.CompareMode = vbTextCompare

    outRow = 2
    For rowIndex = 1 To UBound(data, 1)
        ' A completely blank row is not a record. A partially filled row IS.
        If RowHasAnyInput(data, rowIndex) Then
            processed = processed + 1
            reason = ""
            itemNo = SafeText(data(rowIndex, 1))
            qty = data(rowIndex, 2)
            pol = SafeText(data(rowIndex, 3))
            pod = SafeText(data(rowIndex, 4))
            poNo = SafeText(data(rowIndex, 5))

            If IsError(data(rowIndex, 1)) Or Len(itemNo) = 0 Then
                AddReason reason, "Missing/invalid Varenr"
            End If
            If IsError(data(rowIndex, 3)) Or Len(pol) = 0 Then
                AddReason reason, "Missing/invalid POL"
            End If
            If IsError(data(rowIndex, 4)) Or Len(pod) = 0 Then
                AddReason reason, "Missing/invalid POD"
            End If
            If IsError(data(rowIndex, 5)) Or Len(poNo) = 0 Then
                AddReason reason, "Missing/invalid PO number"
            End If

            qtyNumber = 0
            If IsError(qty) Then
                AddReason reason, "Quantity contains an Excel error"
            ElseIf Not IsNumeric(qty) Then
                AddReason reason, "Quantity is missing or not numeric"
            Else
                qtyNumber = CDbl(qty)
                If qtyNumber <= 0 Then
                    AddReason reason, "Quantity must be greater than zero"
                ElseIf qtyNumber <> Fix(qtyNumber) Then
                    AddReason reason, "Demo assumption: quantity must be a whole number"
                End If
            End If

            ' A PO number is a GROUP KEY, not a unique identifier per line.
            ' It may occur on multiple rows, up to MAX_ITEMS_PER_PO different SKUs.
            If Len(reason) = 0 Then
                If Not groupedItems.Exists(poNo) Then
                    Set skuSet = CreateObject("Scripting.Dictionary")
                    skuSet.CompareMode = vbTextCompare
                    groupedItems.Add poNo, skuSet
                    groupedQty.Add poNo, CDbl(0)
                    groupedCounts.Add poNo, CLng(0)
                Else
                    Set skuSet = groupedItems(poNo)
                End If

                If skuSet.Exists(itemNo) Then
                    AddReason reason, "Same Varenr repeated within this PO (demo rule)"
                ElseIf skuSet.Count >= MAX_ITEMS_PER_PO Then
                    AddReason reason, "PO exceeds " & MAX_ITEMS_PER_PO & " different item numbers"
                Else
                    skuSet.Add itemNo, True
                    groupedQty(poNo) = CDbl(groupedQty(poNo)) + qtyNumber
                    groupedCounts(poNo) = CLng(groupedCounts(poNo)) + 1
                End If
            End If

            If Len(reason) = 0 Then
                status = "READY"
                reason = "Passed demo checks"
                readyCount = readyCount + 1
            Else
                status = "REVIEW"
                reviewCount = reviewCount + 1
            End If

            validationWs.Cells(outRow, 1).Value = rowIndex + 1
            For colIndex = 1 To 5
                validationWs.Cells(outRow, colIndex + 1).Value = data(rowIndex, colIndex)
            Next colIndex
            validationWs.Cells(outRow, 7).Value = status
            validationWs.Cells(outRow, 8).Value = reason
            outRow = outRow + 1
        End If
    Next rowIndex

    summaryWs.Range("A1:B1").Value = Array("Metric", "Value")
    summaryWs.Range("A2:B2").Value = Array("Nonblank input rows", processed)
    summaryWs.Range("A3:B3").Value = Array("READY item lines", readyCount)
    summaryWs.Range("A4:B4").Value = Array("REVIEW item lines", reviewCount)
    summaryWs.Range("A5:B5").Value = Array("PO groups with READY lines", groupedItems.Count)
    summaryWs.Range("A6:B6").Value = Array("External orders created", 0)

    summaryWs.Range("A8:C8").Value = Array("PO_No", "READY distinct Varenr", "Total READY quantity")
    summaryRow = 9
    For Each poKey In groupedItems.Keys
        summaryWs.Cells(summaryRow, 1).Value = CStr(poKey)
        summaryWs.Cells(summaryRow, 2).Value = groupedCounts(poKey)
        summaryWs.Cells(summaryRow, 3).Value = groupedQty(poKey)
        summaryRow = summaryRow + 1
    Next poKey

    FormatHeader validationWs, 1, 8
    FormatHeader summaryWs, 1, 2
    FormatHeader summaryWs, 8, 3

    MsgBox processed & " populated lines inspected: " & readyCount & _
           " READY, " & reviewCount & " REVIEW." & vbCrLf & _
           "No real POs were created.", vbInformation
End Sub

Private Function LastInputRow(ByVal ws As Worksheet) As Long
    Dim foundCell As Range
    Set foundCell = ws.Range("A:E").Find(What:="*", After:=ws.Range("A1"), _
        LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    If foundCell Is Nothing Then
        LastInputRow = 1
    Else
        LastInputRow = foundCell.Row
    End If
End Function

Private Function RowHasAnyInput(ByRef data As Variant, ByVal rowIndex As Long) As Boolean
    Dim columnIndex As Long
    For columnIndex = 1 To 5
        If IsError(data(rowIndex, columnIndex)) Then
            RowHasAnyInput = True
            Exit Function
        End If
        If Len(SafeText(data(rowIndex, columnIndex))) > 0 Then
            RowHasAnyInput = True
            Exit Function
        End If
    Next columnIndex
End Function

Private Function SafeText(ByVal cellValue As Variant) As String
    If IsError(cellValue) Then
        SafeText = ""
    ElseIf IsEmpty(cellValue) Then
        SafeText = ""
    ElseIf IsNull(cellValue) Then
        SafeText = ""
    Else
        SafeText = Trim$(CStr(cellValue))
    End If
End Function

Private Sub AddReason(ByRef reason As String, ByVal detail As String)
    If Len(reason) > 0 Then reason = reason & "; "
    reason = reason & detail
End Sub

Private Function SheetExists(ByVal name As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(name)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function

Private Function GetOrCreateSheet(ByVal name As String) As Worksheet
    If SheetExists(name) Then
        Set GetOrCreateSheet = ThisWorkbook.Worksheets(name)
    Else
        Set GetOrCreateSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetOrCreateSheet.Name = name
    End If
End Function

Private Sub FormatHeader(ByVal ws As Worksheet, ByVal headerRow As Long, _
                         ByVal colCount As Long)
    With ws.Range(ws.Cells(headerRow, 1), ws.Cells(headerRow, colCount))
        .Font.Bold = True
        .Interior.Color = RGB(221, 231, 242)
    End With
    ws.Columns.AutoFit
End Sub
