Attribute VB_Name = "FullPOWorkflowDemo"
Option Explicit

' INDEPENDENT PORTFOLIO DEMONSTRATION — ALL DATA ARE SYNTHETIC.
' This module never connects to SAP, Azure, Datasphere, email or the network.
' The demonstration uses made-up business rules, not employer code.

Private Const SHEET_INPUT As String = "PO_Input"
Private Const SHEET_HISTORY As String = "Historical"
Private Const SHEET_ROUTES As String = "Logistics"
Private Const SHEET_REGISTER As String = "PO_Register"

' Step 1: create a fictional workbook with any desired input volume.
Public Sub SetupFullDemo()
    Dim rawCount As String, n As Long, r As Long, i As Long
    Dim ws As Worksheet, hist As Worksheet, routes As Worksheet, reg As Worksheet
    Dim groupIndex As Long, used As Long, target As Long
    Dim groupSizes As Variant, port As String

    rawCount = InputBox("Number of fictional item lines (1-1000):", _
                        "PO automation portfolio demo", "20")
    If Len(rawCount) = 0 Then Exit Sub
    If Not IsNumeric(rawCount) Then GoTo BadCount
    If CDbl(rawCount) < 1 Or CDbl(rawCount) > 1000 Then GoTo BadCount
    If CDbl(rawCount) <> Fix(CDbl(rawCount)) Then GoTo BadCount
    n = CLng(rawCount)

    Set ws = GetSheet(SHEET_INPUT)
    Set hist = GetSheet(SHEET_HISTORY)
    Set routes = GetSheet(SHEET_ROUTES)
    Set reg = GetSheet(SHEET_REGISTER)

    ClearDemoSheet ws
    ClearDemoSheet hist
    ClearDemoSheet routes
    ClearDemoSheet reg

    ws.Range("A1:P1").Value = Array("Varenr", "Kvantitet", "ETD", "ETA", _
        "POL", "POD", "PO #", "Purpose", "Forwarding Agent", "Incoterms", _
        "Urgency Date", "Container Size", "Discount", "Freight Cost", _
        "Status", "Notes")
    ws.Columns("A").NumberFormat = "@"
    ws.Columns("G").NumberFormat = "@"
    ws.Columns("C:D").NumberFormat = "yyyy-mm-dd"
    ws.Columns("K").NumberFormat = "yyyy-mm-dd"
    ws.Columns("M:N").NumberFormat = "0.00"

    hist.Range("A1:F1").Value = Array("Varenr", "POL", "Incoterms", _
        "FreightRate", "VolumePerUnit", "UoMQuality")
    r = 2
    For i = 1 To 12
        hist.Cells(r, 1).Value = "SKU-" & Format$(i, "000")
        hist.Cells(r, 2).Value = "Shanghai"
        hist.Cells(r, 3).Value = IIf(i Mod 2 = 0, "FOB", "EXW")
        hist.Cells(r, 4).Value = 7 + i / 2
        hist.Cells(r, 5).Value = 0.15 + i / 50
        hist.Cells(r, 6).Value = IIf(i Mod 4 = 0, "UNVERIFIED", "SYNTHETIC")
        r = r + 1
        hist.Cells(r, 1).Value = "SKU-" & Format$(i, "000")
        hist.Cells(r, 2).Value = "Ningbo"
        hist.Cells(r, 3).Value = "FOB"
        hist.Cells(r, 4).Value = 8 + i / 2
        hist.Cells(r, 5).Value = 0.15 + i / 50
        hist.Cells(r, 6).Value = IIf(i Mod 4 = 0, "UNVERIFIED", "SYNTHETIC")
        r = r + 1
    Next i

    routes.Range("A1:E1").Value = Array("POL", "TransitDays", _
        "Forwarding Agent", "DefaultIncoterms", "RouteSurcharge")
    routes.Range("A2:E2").Value = Array("Shanghai", 31, "Demo Forwarder A", "FOB", 85)
    routes.Range("A3:E3").Value = Array("Ningbo", 33, "Demo Forwarder B", "FOB", 95)
    reg.Range("A1:F1").Value = Array("Temporary PO", "Simulated SAP PO", _
        "Item lines", "Quantity", "Result", "Recorded at")

    ' Vary the size of PO groups; these are EXAMPLES, not mandatory limits.
    groupSizes = Array(2, 4, 1, 6, 3, 5)
    groupIndex = 1
    used = 0
    target = CLng(groupSizes(0))
    For i = 1 To n
        If used = target Then
            groupIndex = groupIndex + 1
            used = 0
            target = CLng(groupSizes((groupIndex - 1) Mod 6))
        End If
        port = IIf(groupIndex Mod 2 = 1, "Shanghai", "Ningbo")
        ws.Cells(i + 1, 1).Value = "SKU-" & Format$(((i - 1) Mod 12) + 1, "000")
        ws.Cells(i + 1, 2).Value = ((i - 1) Mod 10 + 1) * 5
        ws.Cells(i + 1, 3).Value = DateSerial(2027, 1, 15) + (groupIndex * 3)
        ws.Cells(i + 1, 5).Value = port
        ws.Cells(i + 1, 6).Value = "Aarhus"
        ws.Cells(i + 1, 7).Value = "TMP-" & Format$(groupIndex, "000")
        used = used + 1
    Next i

    CreateLookupTable hist, "tblHistorical", "A1:F" & (r - 1)
    CreateLookupTable routes, "tblLogistics", "A1:E3"
    StyleHeader ws, 16
    StyleHeader reg, 6
    StyleHeader hist, 6
    StyleHeader routes, 5
    ws.Columns("A:P").AutoFit

    RefreshDemoSuggestions
    ValidateDemoInput
    MsgBox n & " fictional lines created. Review PO_Input, then run " & _
           "SimulatePOCreation.", vbInformation
    Exit Sub

BadCount:
    MsgBox "Enter a whole number between 1 and 1000.", vbExclamation
End Sub

' Step 2: generate user-facing proposals from fictional reference tables.
' Excel Power Query may refresh those tables first; this stand-alone demo
' deliberately also works without installing the optional M query.
Public Sub RefreshDemoSuggestions()
    Dim ws As Worksheet, hist As Worksheet, routes As Worksheet
    Dim lastRow As Long, lastHist As Long, lastRoute As Long
    Dim r As Long, hr As Long, rr As Long
    Dim sku As String, pol As String, terms As String
    Dim agent As String, routeTerms As String, uomQuality As String
    Dim days As Long, rate As Double, volume As Double, surcharge As Double
    Dim qty As Variant, hasHistory As Boolean, hasRoute As Boolean

    If Not SheetExists(SHEET_INPUT) Or Not SheetExists(SHEET_HISTORY) _
       Or Not SheetExists(SHEET_ROUTES) Then
        MsgBox "First run SetupFullDemo.", vbExclamation
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets(SHEET_INPUT)
    Set hist = ThisWorkbook.Worksheets(SHEET_HISTORY)
    Set routes = ThisWorkbook.Worksheets(SHEET_ROUTES)
    lastRow = LastUsedInInput(ws)
    lastHist = hist.Cells(hist.Rows.Count, "A").End(xlUp).Row
    lastRoute = routes.Cells(routes.Rows.Count, "A").End(xlUp).Row

    For r = 2 To lastRow
        If Not RowHasInput(ws, r) Then GoTo NextRow
        If Left$(CellText(ws.Cells(r, 7)), 4) = "SIM-" Then GoTo NextRow

        sku = CellText(ws.Cells(r, 1))
        pol = CellText(ws.Cells(r, 5))
        qty = ws.Cells(r, 2).Value
        terms = "": agent = "": routeTerms = "": uomQuality = ""
        days = 0: rate = 0: volume = 0: surcharge = 0
        hasHistory = False: hasRoute = False

        For hr = 2 To lastHist
            If StrComp(CellText(hist.Cells(hr, 1)), sku, vbTextCompare) = 0 _
               And StrComp(CellText(hist.Cells(hr, 2)), pol, vbTextCompare) = 0 Then
                terms = CellText(hist.Cells(hr, 3))
                rate = CDbl(hist.Cells(hr, 4).Value)
                volume = CDbl(hist.Cells(hr, 5).Value)
                uomQuality = CellText(hist.Cells(hr, 6))
                hasHistory = True
                Exit For
            End If
        Next hr

        For rr = 2 To lastRoute
            If StrComp(CellText(routes.Cells(rr, 1)), pol, vbTextCompare) = 0 Then
                days = CLng(routes.Cells(rr, 2).Value)
                agent = CellText(routes.Cells(rr, 3))
                routeTerms = CellText(routes.Cells(rr, 4))
                surcharge = CDbl(routes.Cells(rr, 5).Value)
                hasRoute = True
                Exit For
            End If
        Next rr

        ' We never overwrite a coordinator's manually entered values.
        If hasRoute Then
            If IsEmpty(ws.Cells(r, 4).Value) And IsDate(ws.Cells(r, 3).Value) Then
                ws.Cells(r, 4).Value = DateAdd("d", days, CDate(ws.Cells(r, 3).Value))
            End If
            If Len(CellText(ws.Cells(r, 9))) = 0 Then ws.Cells(r, 9).Value = agent
        End If
        If Len(CellText(ws.Cells(r, 10))) = 0 Then
            If Len(terms) > 0 Then
                ws.Cells(r, 10).Value = terms
            ElseIf hasRoute Then
                ws.Cells(r, 10).Value = routeTerms
            End If
        End If

        If hasHistory And hasRoute And Not IsError(qty) Then
            If IsNumeric(qty) Then
                If CDbl(qty) > 0 Then
                    If Len(CellText(ws.Cells(r, 12))) = 0 Then
                        If CDbl(qty) * volume <= 32 Then
                            ws.Cells(r, 12).Value = "20FT / ESTIMATE"
                        ElseIf CDbl(qty) * volume <= 65 Then
                            ws.Cells(r, 12).Value = "40FT / ESTIMATE"
                        Else
                            ws.Cells(r, 12).Value = "CHECK CAPACITY"
                        End If
                    End If
                    If Len(CellText(ws.Cells(r, 14))) = 0 Then
                        ws.Cells(r, 14).Value = Round(CDbl(qty) * rate + surcharge, 2)
                    End If
                End If
            End If
        End If
NextRow:
    Next r
    ws.Columns("A:P").AutoFit
End Sub

' Step 3: check populated rows before creating fictional orders.
Public Sub ValidateDemoInput()
    Dim ws As Worksheet, lastRow As Long, r As Long
    Dim reasons As String, tmp As String, q As Variant

    If Not SheetExists(SHEET_INPUT) Then
        MsgBox "First run SetupFullDemo.", vbExclamation
        Exit Sub
    End If
    Set ws = ThisWorkbook.Worksheets(SHEET_INPUT)
    lastRow = LastUsedInInput(ws)
    For r = 2 To lastRow
        If Not RowHasInput(ws, r) Then
            ws.Cells(r, 15).ClearContents
            ws.Cells(r, 16).ClearContents
        Else
            tmp = CellText(ws.Cells(r, 7))
            If Left$(tmp, 4) = "SIM-" Then
                ws.Cells(r, 15).Value = "SIMULATED"
                ws.Cells(r, 16).Value = "Simulated ID assigned; do not submit again"
            Else
                reasons = ""
                If Len(CellText(ws.Cells(r, 1))) = 0 Then AddIssue reasons, "Missing Varenr"
                q = ws.Cells(r, 2).Value
                If IsError(q) Then
                    AddIssue reasons, "Kvantitet has Excel error"
                ElseIf Not IsNumeric(q) Then
                    AddIssue reasons, "Kvantitet must be numeric"
                ElseIf CDbl(q) <= 0 Then
                    AddIssue reasons, "Kvantitet must be positive"
                ElseIf CDbl(q) <> Fix(CDbl(q)) Then
                    AddIssue reasons, "This demo expects whole-number quantities"
                End If
                If Not IsDate(ws.Cells(r, 3).Value) Then AddIssue reasons, "Invalid ETD"
                If Not IsDate(ws.Cells(r, 4).Value) Then AddIssue reasons, "Missing/invalid ETA"
                If Len(CellText(ws.Cells(r, 5))) = 0 Then AddIssue reasons, "Missing POL"
                If Len(CellText(ws.Cells(r, 6))) = 0 Then AddIssue reasons, "Missing POD"
                If Len(tmp) = 0 Then AddIssue reasons, "Missing PO #"
                If Len(CellText(ws.Cells(r, 9))) = 0 Then AddIssue reasons, "Missing forwarding agent"
                If Len(CellText(ws.Cells(r, 10))) = 0 Then AddIssue reasons, "Missing Incoterms"

                If Len(reasons) = 0 Then
                    ws.Cells(r, 15).Value = "READY"
                    ws.Cells(r, 16).Value = "Check proposals manually. Container fit is NOT verified."
                Else
                    ws.Cells(r, 15).Value = "REVIEW"
                    ws.Cells(r, 16).Value = reasons
                End If
            End If
        End If
    Next r
End Sub

' Step 4: simulate sequential group creation. NO real SAP, no emails.
' A group containing any REVIEW line is held back entirely.
Public Sub SimulatePOCreation()
    Dim ws As Worksheet, reg As Worksheet
    Dim lastRow As Long, r As Long, logRow As Long, nextNumber As Long
    Dim groups As Object, invalidGroups As Object
    Dim groupKey As Variant, key As String, id As String
    Dim quantity As Double, lineCount As Long
    Dim nCreated As Long, nBlocked As Long, nUnassigned As Long

    If Not SheetExists(SHEET_INPUT) Or Not SheetExists(SHEET_REGISTER) Then
        MsgBox "First run SetupFullDemo.", vbExclamation
        Exit Sub
    End If
    ValidateDemoInput
    Set ws = ThisWorkbook.Worksheets(SHEET_INPUT)
    Set reg = ThisWorkbook.Worksheets(SHEET_REGISTER)
    lastRow = LastUsedInInput(ws)
    Set groups = CreateObject("Scripting.Dictionary")
    Set invalidGroups = CreateObject("Scripting.Dictionary")
    groups.CompareMode = vbTextCompare
    invalidGroups.CompareMode = vbTextCompare

    For r = 2 To lastRow
        If RowHasInput(ws, r) Then
            key = CellText(ws.Cells(r, 7))
            If Len(key) = 0 Then
                nUnassigned = nUnassigned + 1
            ElseIf Left$(key, 4) <> "SIM-" Then
                If Not groups.Exists(key) Then groups.Add key, True
                If CellText(ws.Cells(r, 15)) <> "READY" Then invalidGroups(key) = True
            End If
        End If
    Next r

    nextNumber = 1
    For r = 2 To reg.Cells(reg.Rows.Count, "B").End(xlUp).Row
        id = CellText(reg.Cells(r, 2))
        If Left$(id, 7) = "SIM-PO-" Then
            If IsNumeric(Mid$(id, 8)) Then
                If CLng(Mid$(id, 8)) >= nextNumber Then
                    nextNumber = CLng(Mid$(id, 8)) + 1
                End If
            End If
        End If
    Next r

    For Each groupKey In groups.Keys
        If invalidGroups.Exists(CStr(groupKey)) Then
            nBlocked = nBlocked + 1
        Else
            id = "SIM-PO-" & Format$(nextNumber, "0000")
            nextNumber = nextNumber + 1
            quantity = 0
            lineCount = 0
            For r = 2 To lastRow
                If StrComp(CellText(ws.Cells(r, 7)), CStr(groupKey), vbTextCompare) = 0 Then
                    lineCount = lineCount + 1
                    quantity = quantity + CDbl(ws.Cells(r, 2).Value)
                End If
            Next r

            ' Record first, then replace provisional PO on each grouped line.
            logRow = reg.Cells(reg.Rows.Count, "A").End(xlUp).Row + 1
            reg.Cells(logRow, 1).Value = CStr(groupKey)
            reg.Cells(logRow, 2).Value = id
            reg.Cells(logRow, 3).Value = lineCount
            reg.Cells(logRow, 4).Value = quantity
            reg.Cells(logRow, 5).Value = "SIMULATED — no external system"
            reg.Cells(logRow, 6).Value = Now
            For r = 2 To lastRow
                If StrComp(CellText(ws.Cells(r, 7)), CStr(groupKey), vbTextCompare) = 0 Then
                    ws.Cells(r, 7).Value = id
                    ws.Cells(r, 15).Value = "SIMULATED"
                    ws.Cells(r, 16).Value = "Fictional PO created; order email remains manual"
                End If
            Next r
            nCreated = nCreated + 1
        End If
    Next groupKey

    reg.Columns("A:F").AutoFit
    ws.Columns("A:P").AutoFit
    MsgBox nCreated & " PO group(s) SIMULATED; " & nBlocked & _
           " group(s) held for review; " & nUnassigned & _
           " row(s) missing a PO number." & vbCrLf & _
           "No SAP orders or emails were created.", vbInformation
End Sub

Private Sub ClearDemoSheet(ByVal ws As Worksheet)
    Do While ws.ListObjects.Count > 0
        ws.ListObjects(1).Delete
    Loop
    ws.Cells.Clear
End Sub

Private Sub CreateLookupTable(ByVal ws As Worksheet, ByVal tableName As String, _
                              ByVal region As String)
    Dim lo As ListObject
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range(region), , xlYes)
    lo.Name = tableName
    lo.TableStyle = "TableStyleMedium2"
End Sub

Private Sub AddIssue(ByRef issues As String, ByVal message As String)
    If Len(issues) > 0 Then issues = issues & "; "
    issues = issues & message
End Sub

Private Function CellText(ByVal cell As Range) As String
    If IsError(cell.Value) Then
        CellText = ""
    ElseIf IsEmpty(cell.Value) Then
        CellText = ""
    Else
        CellText = Trim$(CStr(cell.Value))
    End If
End Function

Private Function RowHasInput(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim c As Long
    For c = 1 To 14
        If IsError(ws.Cells(r, c).Value) Then
            RowHasInput = True
            Exit Function
        End If
        If Len(CellText(ws.Cells(r, c))) > 0 Then
            RowHasInput = True
            Exit Function
        End If
    Next c
End Function

Private Function LastUsedInInput(ByVal ws As Worksheet) As Long
    Dim lastCell As Range
    Set lastCell = ws.Range("A:N").Find(What:="*", After:=ws.Range("A1"), _
        LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    If lastCell Is Nothing Then
        LastUsedInInput = 1
    Else
        LastUsedInInput = lastCell.Row
    End If
End Function

Private Function SheetExists(ByVal name As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(name)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function

Private Function GetSheet(ByVal name As String) As Worksheet
    If SheetExists(name) Then
        Set GetSheet = ThisWorkbook.Worksheets(name)
    Else
        Set GetSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetSheet.Name = name
    End If
End Function

Private Sub StyleHeader(ByVal ws As Worksheet, ByVal count As Long)
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, count))
        .Font.Bold = True
        .Interior.Color = RGB(20, 54, 80)
        .Font.Color = RGB(255, 255, 255)
        .RowHeight = 27
    End With
    ws.Columns.AutoFit
End Sub
