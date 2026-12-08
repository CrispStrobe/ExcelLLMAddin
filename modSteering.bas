Attribute VB_Name = "modSteering"
' modSteering: portable Excel steering recipes for the VBA agent.
'
' Port of officejs/src/core/steering.ts + the run_steering executor in
' officejs/src/excelTools.ts. The same JSON task file (steering/*.json, also run
' by excel-steer on the desktop) can be replayed from the VBA task pane:
'
'   {"name": "...", "recalc": true, "ops": [{"op": "set_value", "ref": "A1", ...}]}
'
' NormalizeSteeringTask validates the WHOLE task before anything is written and
' rejects unknown operations, so a recipe that no longer matches the vocabulary
' fails loudly instead of half-applying. Validation errors are raised with
' "steering: ..." messages matching the TypeScript ones.
'
' Pure ASCII and no VBScript.RegExp (unavailable on Mac): A1 parsing uses Like.
Option Explicit

Private Const MAX_OPS As Long = 500
Private Const ERR_STEERING As Long = vbObjectError + 1513

' ---- validation ---------------------------------------------------------------

' Accepts a parsed task (Dictionary) or its JSON text. Returns a normalised
' Dictionary: name, description (strings, "" if absent), recalc (Boolean) and
' ops (Collection of Dictionaries with every optional key present).
Public Function NormalizeSteeringTask(ByVal taskInput As Variant) As Dictionary
    Dim raw As Object
    If IsObject(taskInput) Then
        Set raw = taskInput
    ElseIf VarType(taskInput) = vbString Then
        Set raw = JsonConverter.ParseJson(CStr(taskInput))
    End If
    If raw Is Nothing Then SteerFail "task must be an object"
    If TypeName(raw) <> "Dictionary" Then SteerFail "task must be an object"

    Dim opsRaw As Object
    If raw.Exists("ops") Then
        If IsObject(raw("ops")) Then Set opsRaw = raw("ops")
    End If
    If opsRaw Is Nothing Then SteerFail "task needs a non-empty ""ops"" array"
    If TypeName(opsRaw) <> "Collection" Then SteerFail "task needs a non-empty ""ops"" array"
    If opsRaw.Count = 0 Then SteerFail "task needs a non-empty ""ops"" array"
    If opsRaw.Count > MAX_OPS Then SteerFail "a task may contain at most " & MAX_OPS & " operations"

    Dim ops As New Collection, i As Long
    For i = 1 To opsRaw.Count
        ops.Add NormalizeOp(opsRaw, i)
    Next i

    Dim task As New Dictionary
    task.Add "name", OptionalText(raw, "name")
    task.Add "description", OptionalText(raw, "description")
    task.Add "recalc", IsTrue(raw, "recalc")
    task.Add "ops", ops
    Set NormalizeSteeringTask = task
End Function

' opsRaw(i) is read here rather than passed in: a Variant holding a JSON scalar
' would otherwise need its own Set/Let branch.
Private Function NormalizeOp(ByVal opsRaw As Collection, ByVal i As Long) As Dictionary
    Dim opIndex As Long
    opIndex = i - 1  ' zero-based in messages, like the TypeScript port
    If Not IsObject(opsRaw(i)) Then SteerFail "op " & opIndex & " must be an object"
    Dim raw As Object
    Set raw = opsRaw(i)
    If TypeName(raw) <> "Dictionary" Then SteerFail "op " & opIndex & " must be an object"

    Dim opName As String
    If raw.Exists("op") Then
        If Not IsObject(raw("op")) Then
            If Not IsNull(raw("op")) Then opName = CStr(raw("op"))
        End If
    End If

    Dim d As New Dictionary
    d.Add "op", opName
    d.Add "sheet", OptionalText(raw, "sheet", True)

    Select Case opName
        Case "set_value"
            d.Add "ref", RequireCell(raw, "ref")
            If Not raw.Exists("value") Then SteerFail "op " & opIndex & " set_value needs a scalar value"
            If IsObject(raw("value")) Then SteerFail "op " & opIndex & " set_value needs a scalar value"
            Select Case VarType(raw("value"))
                Case vbNull, vbString, vbBoolean, vbDouble, vbLong, vbInteger, vbSingle, vbCurrency, vbDecimal
                    d.Add "value", raw("value")
                Case Else
                    SteerFail "op " & opIndex & " set_value needs a scalar value"
            End Select
        Case "set_formula"
            d.Add "range", RequireRange(raw, "range")
            d.Add "formula", RequireText(raw, "formula")
        Case "format"
            d.Add "range", RequireRange(raw, "range")
            d.Add "bold", OptionalBool(raw, "bold")
            d.Add "italic", OptionalBool(raw, "italic")
            d.Add "font_size", OptionalNumber(raw, "font_size")
            d.Add "font_color", OptionalText(raw, "font_color")
            d.Add "fill", OptionalText(raw, "fill")
            d.Add "number_format", OptionalText(raw, "number_format")
            Dim align As String
            If raw.Exists("align") Then
                If IsObject(raw("align")) Or VarType(raw("align")) <> vbString Then
                    SteerFail "op " & opIndex & " has an unsupported alignment"
                End If
                align = CStr(raw("align"))
                Select Case align
                    Case "left", "center", "right", "general"
                    Case Else: SteerFail "op " & opIndex & " has an unsupported alignment"
                End Select
            End If
            d.Add "align", align
        Case "merge"
            d.Add "range", RequireRange(raw, "range")
            ' Centred unless the recipe says exactly false.
            Dim centerIt As Boolean
            centerIt = True
            If raw.Exists("center") Then
                If VarType(raw("center")) = vbBoolean Then centerIt = raw("center")
            End If
            d.Add "center", centerIt
        Case "unmerge"
            d.Add "range", RequireRange(raw, "range")
        Case "column_width"
            Dim widthValue As Double
            widthValue = OptionalNumber(raw, "width")
            If Not (widthValue > 0) Then SteerFail "op " & opIndex & " column_width must be positive"
            d.Add "col", RequireColumn(raw, "col")
            d.Add "width", widthValue
            Dim cu As String
            cu = OptionalText(raw, "unit")
            If cu <> "points" And cu <> "px" Then cu = "chars"
            d.Add "unit", cu
        Case "row_height"
            Dim heightValue As Double, rowNum As Double
            heightValue = OptionalNumber(raw, "height")
            If Not (heightValue > 0) Then SteerFail "op " & opIndex & " row_height must be positive"
            rowNum = OptionalNumber(raw, "row")
            If rowNum < 1 Or rowNum <> Int(rowNum) Or rowNum > 1048576 Then
                SteerFail "op " & opIndex & " row_height needs a 1-based row"
            End If
            d.Add "row", CLng(rowNum)
            d.Add "height", heightValue
            Dim ru As String
            ru = OptionalText(raw, "unit")
            If ru <> "px" Then ru = "points"
            d.Add "unit", ru
        Case "add_sheet"
            d.Add "name", RequireText(raw, "name")
        Case "rename_sheet"
            d.Add "from", RequireText(raw, "from")
            d.Add "to", RequireText(raw, "to")
        Case "recalculate"
        Case "assert"
            d.Add "ref", RequireCell(raw, "ref")
            ' Missing or null compares as "" (TypeScript: String(equals ?? "")).
            Dim expected As String
            If raw.Exists("equals") Then
                If IsObject(raw("equals")) Then SteerFail "op " & opIndex & " assert needs a scalar ""equals"""
                If Not IsNull(raw("equals")) Then expected = ScalarText(raw("equals"))
            End If
            d.Add "equals", expected
        Case Else
            SteerFail "unknown op """ & opName & """"
    End Select
    Set NormalizeOp = d
End Function

Private Sub SteerFail(ByVal message As String)
    Err.Raise ERR_STEERING, "modSteering", "steering: " & message
End Sub

Private Function RequireText(ByVal raw As Object, ByVal field As String) As String
    If raw.Exists(field) Then
        If Not IsObject(raw(field)) Then
            If VarType(raw(field)) = vbString Then
                RequireText = Trim$(CStr(raw(field)))
                If RequireText <> "" Then Exit Function
            End If
        End If
    End If
    SteerFail """" & field & """ must be a non-empty string"
End Function

Private Function RequireCell(ByVal raw As Object, ByVal field As String) As String
    RequireCell = RequireText(raw, field)
    If Not IsA1Cell(RequireCell) Then SteerFail """" & field & """ is not an A1 cell (" & RequireCell & ")"
End Function

Private Function RequireRange(ByVal raw As Object, ByVal field As String) As String
    RequireRange = RequireText(raw, field)
    If Not IsA1Range(RequireRange) Then SteerFail """" & field & """ is not an A1 range (" & RequireRange & ")"
End Function

Private Function RequireColumn(ByVal raw As Object, ByVal field As String) As String
    RequireColumn = RequireText(raw, field)
    Dim p As Long
    p = 1
    If Not (ScanLetters(RequireColumn, p) And p = Len(RequireColumn) + 1) Then
        SteerFail """" & field & """ is not a column letter (" & RequireColumn & ")"
    End If
End Function

' "" when absent, null or not a string; trimmed when trimIt.
Private Function OptionalText(ByVal raw As Object, ByVal field As String, Optional ByVal trimIt As Boolean = False) As String
    If Not raw.Exists(field) Then Exit Function
    If IsObject(raw(field)) Then Exit Function
    If VarType(raw(field)) <> vbString Then Exit Function
    OptionalText = CStr(raw(field))
    If trimIt Then OptionalText = Trim$(OptionalText)
End Function

' Tri-state: Empty (not given), True or False.
Private Function OptionalBool(ByVal raw As Object, ByVal field As String) As Variant
    If Not raw.Exists(field) Then Exit Function
    If IsObject(raw(field)) Then Exit Function
    If VarType(raw(field)) = vbBoolean Then OptionalBool = CBool(raw(field))
End Function

' 0 when absent or not a JSON number.
Private Function OptionalNumber(ByVal raw As Object, ByVal field As String) As Double
    If Not raw.Exists(field) Then Exit Function
    If IsObject(raw(field)) Then Exit Function
    Select Case VarType(raw(field))
        Case vbDouble, vbLong, vbInteger, vbSingle, vbCurrency, vbDecimal
            OptionalNumber = CDbl(raw(field))
    End Select
End Function

Private Function IsTrue(ByVal raw As Object, ByVal field As String) As Boolean
    If Not raw.Exists(field) Then Exit Function
    If IsObject(raw(field)) Then Exit Function
    If VarType(raw(field)) = vbBoolean Then IsTrue = CBool(raw(field))
End Function

' ---- A1 parsing ---------------------------------------------------------------

' [$]letters(1-3)[$]digits(no leading zero)
Private Function ScanCell(ByVal s As String, ByRef p As Long) As Boolean
    If Mid$(s, p, 1) = "$" Then p = p + 1
    If Not ScanLetters(s, p) Then Exit Function
    If Mid$(s, p, 1) = "$" Then p = p + 1
    If Not (Mid$(s, p, 1) Like "[1-9]") Then Exit Function
    p = p + 1
    Do While p <= Len(s)
        If Not (Mid$(s, p, 1) Like "#") Then Exit Do
        p = p + 1
    Loop
    ScanCell = True
End Function

Private Function ScanLetters(ByVal s As String, ByRef p As Long) As Boolean
    Dim n As Long
    Do While p <= Len(s)
        If Not (Mid$(s, p, 1) Like "[A-Za-z]") Then Exit Do
        n = n + 1
        p = p + 1
    Loop
    ScanLetters = (n >= 1 And n <= 3)
End Function

Public Function IsA1Cell(ByVal s As String) As Boolean
    Dim p As Long
    p = 1
    If ScanCell(s, p) Then IsA1Cell = (p = Len(s) + 1)
End Function

Public Function IsA1Range(ByVal s As String) As Boolean
    Dim p As Long
    p = 1
    If Not ScanCell(s, p) Then Exit Function
    If p = Len(s) + 1 Then IsA1Range = True: Exit Function
    If Mid$(s, p, 1) <> ":" Then Exit Function
    p = p + 1
    If ScanCell(s, p) Then IsA1Range = (p = Len(s) + 1)
End Function

' ---- units and text -------------------------------------------------------------

' Excel's character width to points (Calibri 11, 96 dpi), as in steering.ts.
Public Function ColumnWidthToPoints(ByVal widthValue As Double, Optional ByVal unit As String = "chars") As Double
    Select Case unit
        Case "px": ColumnWidthToPoints = widthValue * 72 / 96
        Case "points": ColumnWidthToPoints = widthValue
        Case Else: ColumnWidthToPoints = widthValue * 7 * 72 / 96
    End Select
End Function

Public Function RowHeightToPoints(ByVal heightValue As Double, Optional ByVal unit As String = "points") As Double
    If unit = "px" Then RowHeightToPoints = heightValue * 72 / 96 Else RowHeightToPoints = heightValue
End Function

' Locale-independent text of a JSON scalar, so assert compares "3.5" with 3.5
' the same way on a German Excel (CStr would give "3,5").
Public Function ScalarText(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbNull, vbEmpty: ScalarText = ""
        Case vbBoolean: ScalarText = IIf(v, "true", "false")
        Case vbDouble, vbLong, vbInteger, vbSingle, vbCurrency, vbDecimal, vbByte
            ScalarText = Trim$(Str$(v))
            If Left$(ScalarText, 1) = "." Then ScalarText = "0" & ScalarText
            If Left$(ScalarText, 2) = "-." Then ScalarText = "-0" & Mid$(ScalarText, 2)
        Case vbDate: ScalarText = Trim$(Str$(CDbl(v)))
        Case vbError: ScalarText = "#ERROR"
        Case Else: ScalarText = CStr(v)
    End Select
End Function

Public Function SummarizeSteeringTask(ByVal task As Dictionary) As String
    Dim counts As New Dictionary, seen As New Collection, i As Long, k As String
    For i = 1 To task("ops").Count
        k = task("ops")(i)("op")
        If counts.Exists(k) Then
            counts(k) = counts(k) + 1
        Else
            counts.Add k, 1
            seen.Add k
        End If
    Next i
    Dim parts As String
    For i = 1 To seen.Count
        parts = parts & IIf(parts = "", "", ", ") & counts(seen(i)) & "x " & seen(i)
    Next i
    SummarizeSteeringTask = TaskLabel(task) & ": " & task("ops").Count & " ops (" & parts & ")"
End Function

Private Function TaskLabel(ByVal task As Dictionary) As String
    TaskLabel = task("name")
    If TaskLabel = "" Then TaskLabel = "steering task"
End Function

' ---- execution (native Excel) ---------------------------------------------------

' Validate, then apply every op in order. Validation errors are raised before
' any write. A failure while applying stops there and reports how far it got:
' unlike Office.js there is no batch to discard, so earlier ops stay applied.
Public Function RunSteeringTask(ByVal taskInput As Variant) As String
    Dim task As Dictionary
    Set task = NormalizeSteeringTask(taskInput)

    Dim done As String, i As Long, op As Dictionary
    On Error GoTo OpFailed
    For i = 1 To task("ops").Count
        Set op = task("ops")(i)
        done = done & IIf(done = "", "", "; ") & ApplySteeringOp(op)
    Next i
    If task("recalc") Then Application.CalculateFull
    On Error GoTo 0
    RunSteeringTask = TaskLabel(task) & ": " & task("ops").Count & " ops applied - " & done
    Exit Function

OpFailed:
    Dim msg As String
    msg = Err.Description
    On Error GoTo 0
    If i > task("ops").Count Then
        Err.Raise ERR_STEERING, "modSteering", "steering: recalculation failed after all ops: " & msg
    End If
    Err.Raise ERR_STEERING, "modSteering", "steering: op " & (i - 1) & " (" & op("op") & ") failed: " & msg & _
        IIf(done = "", "; nothing was applied", "; already applied: " & done)
End Function

Private Function SteerSheet(ByVal sheetName As String) As Worksheet
    If sheetName = "" Then
        Set SteerSheet = Application.ActiveSheet
    Else
        Set SteerSheet = Application.ActiveWorkbook.Worksheets(sheetName)
    End If
End Function

Private Function ApplySteeringOp(ByVal op As Dictionary) As String
    Dim rng As Range, ws As Worksheet
    Select Case op("op")
        Case "set_value"
            Set rng = SteerSheet(op("sheet")).Range(op("ref"))
            If IsNull(op("value")) Then rng.ClearContents Else rng.value = op("value")
            ApplySteeringOp = "set_value " & op("ref")
        Case "set_formula"
            Set rng = SteerSheet(op("sheet")).Range(op("range"))
            ' One A1 formula over a range: relative references adjust per cell.
            If Left$(op("formula"), 1) = "=" Then rng.formula = op("formula") Else rng.formula = "=" & op("formula")
            ApplySteeringOp = "set_formula " & op("range")
        Case "format"
            Set rng = SteerSheet(op("sheet")).Range(op("range"))
            If Not IsEmpty(op("bold")) Then rng.Font.Bold = op("bold")
            If Not IsEmpty(op("italic")) Then rng.Font.Italic = op("italic")
            If op("font_size") > 0 Then rng.Font.Size = op("font_size")
            If op("font_color") <> "" Then rng.Font.Color = HexToColor(op("font_color"))
            If op("fill") <> "" Then rng.Interior.Color = HexToColor(op("fill"))
            If op("number_format") <> "" Then rng.NumberFormat = op("number_format")
            Select Case op("align")
                Case "left": rng.HorizontalAlignment = xlLeft
                Case "center": rng.HorizontalAlignment = xlCenter
                Case "right": rng.HorizontalAlignment = xlRight
                Case "general": rng.HorizontalAlignment = xlGeneral
            End Select
            ApplySteeringOp = "format " & op("range")
        Case "merge"
            MergeRange SteerSheet(op("sheet")).Range(op("range")), op("center")
            ApplySteeringOp = "merge " & op("range")
        Case "unmerge"
            SteerSheet(op("sheet")).Range(op("range")).UnMerge
            ApplySteeringOp = "unmerge " & op("range")
        Case "column_width"
            SetColumnWidthPoints SteerSheet(op("sheet")), op("col"), op("width"), op("unit")
            ApplySteeringOp = "column_width " & op("col") & "=" & ScalarText(op("width"))
        Case "row_height"
            SteerSheet(op("sheet")).rows(op("row")).RowHeight = RowHeightToPoints(op("height"), op("unit"))
            ApplySteeringOp = "row_height " & op("row") & "=" & ScalarText(op("height"))
        Case "add_sheet"
            Set ws = Application.ActiveWorkbook.Worksheets.Add( _
                After:=Application.ActiveWorkbook.Worksheets(Application.ActiveWorkbook.Worksheets.Count))
            ws.Name = op("name")
            ApplySteeringOp = "add_sheet " & op("name")
        Case "rename_sheet"
            Application.ActiveWorkbook.Worksheets(op("from")).Name = op("to")
            ApplySteeringOp = "rename_sheet " & op("from") & "->" & op("to")
        Case "recalculate"
            Application.CalculateFull
            ApplySteeringOp = "recalculate"
        Case "assert"
            Dim actual As String
            actual = ScalarText(SteerSheet(op("sheet")).Range(op("ref")).Cells(1, 1).Value2)
            ApplySteeringOp = "assert " & op("ref") & ": expected """ & op("equals") & """, got """ & actual & """ " & _
                IIf(actual = op("equals"), "OK", "MISMATCH")
    End Select
End Function

' Shared with modAgent's merge_cells tool. Merging never asks about discarding
' the other cells' values: DisplayAlerts is off for the call and restored.
Public Function MergeRange(ByVal rng As Range, ByVal centerIt As Boolean) As String
    Dim alerts As Boolean
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error GoTo Restore
    rng.Merge
    If centerIt Then rng.HorizontalAlignment = xlCenter
Restore:
    Application.DisplayAlerts = alerts
    If Err.Number <> 0 Then Err.Raise Err.Number, Err.Source, Err.Description
    MergeRange = "Merged " & rng.Address(False, False)
End Function

' Excel's ColumnWidth is in characters of the default font, so a width in
' points is reached by scaling: the ratio ColumnWidth/Width is per workbook
' constant apart from cell padding, and the second pass absorbs that.
Public Sub SetColumnWidthPoints(ByVal ws As Worksheet, ByVal col As String, ByVal widthValue As Double, ByVal unit As String)
    Dim c As Range
    Set c = ws.Columns(col)
    If unit = "chars" Then
        c.ColumnWidth = widthValue
        Exit Sub
    End If
    Dim targetPoints As Double, attempt As Long
    targetPoints = ColumnWidthToPoints(widthValue, unit)
    If c.ColumnWidth = 0 Then c.ColumnWidth = 8.43
    For attempt = 1 To 2
        If c.Width > 0 Then c.ColumnWidth = Application.WorksheetFunction.Min(255, c.ColumnWidth * targetPoints / c.Width)
    Next attempt
End Sub
