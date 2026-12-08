Attribute VB_Name = "modAgent"
' modAgent: a tool-calling agent that edits the active worksheet, ported from the
' Office.js agent (officejs/src/core/agent.ts + excelTools.ts). Works offline with
' local Ollama. The model is given Excel "tools" (read/write ranges, formulas,
' formatting, sheets) and loops via function-calling until done. Mutating tools
' are queued and applied only after the user approves.
'
' Entry point: run the RunAgent macro (Tools > Macro), or wire a shortcut.
Option Explicit

Private Const AGENT_SYSTEM As String = _
    "You are an assistant operating on the user's Excel worksheet via tools. " & _
    "Read what you need, then make the requested changes in small, verifiable steps. " & _
    "Prefer writing formulas over hardcoded values when it fits. Address ranges use A1 " & _
    "notation (e.g. Sheet1!B2:B10). When the task is done, reply with a short summary " & _
    "and no further tool call."

' MCP tool names active this run, for routing tool calls to the MCP server.
Private mMcpNames As Object

' ---- entry point ------------------------------------------------------------

Public Sub RunAgent()
    Dim instruction As String
    instruction = InputBox( _
        "Describe the change for the agent to make on this sheet:" & vbLf & vbLf & _
        "e.g. In D1 put the sum of B2:B10, then bold anything over 100", _
        "LLM Agent")
    If Trim(instruction) = "" Then Exit Sub

    Application.StatusBar = "Agent working..."
    Dim result As String
    result = RunAgentLoop(instruction)
    Application.StatusBar = False

    MsgBox result, vbInformation, "LLM Agent"
End Sub

' Run the tool-calling loop. Returns a log + final summary. Write tools are queued
' and, at the end, applied only if the user confirms.
Public Function RunAgentLoop(instruction As String, Optional maxSteps As Long = 8, _
                             Optional provider As String = "", Optional model As String = "", _
                             Optional autoApply As Boolean = False) As String
    On Error GoTo Fail
    If maxSteps < 1 Then Err.Raise 5, "RunAgentLoop", "maxSteps must be positive."
    EnsureConfig
    If provider = "" Then provider = CurrentProvider
    If model = "" Then model = CurrentModel
    provider = LCase$(Trim$(provider))
    Dim nativeOllama As Boolean
    nativeOllama = (provider = "ollama")

    Dim messages As New Collection
    messages.Add MsgDict("system", AGENT_SYSTEM)
    messages.Add MsgDict("user", instruction)

    Dim tools As Collection
    Set tools = GetAgentTools()
    Dim allowed As New Dictionary
    Dim ti As Long
    For ti = 1 To tools.Count
        allowed.Add CStr(tools(ti)("function")("name")), True
    Next ti

    ' Merge in remote MCP tools if a server is configured (see modMcp.SetMcpServer).
    Set mMcpNames = New Dictionary
    If modMcp.McpUrl <> "" Then
        Dim mcpTools As Collection
        Set mcpTools = modMcp.McpListTools(modMcp.McpUrl, modMcp.McpToken)
        If Not mcpTools Is Nothing Then
            Dim mi As Long
            For mi = 1 To mcpTools.Count
                Dim remoteName As String
                remoteName = CStr(mcpTools(mi)("function")("name"))
                ' Never let a remote tool shadow a built-in or another remote tool.
                If Not allowed.Exists(remoteName) Then
                    tools.Add mcpTools(mi)
                    allowed.Add remoteName, True
                    mMcpNames.Add remoteName, True
                End If
            Next mi
        End If
    End If

    Dim pending As New Collection
    Dim log As String
    Dim iStep As Long

    For iStep = 1 To maxSteps
        Dim assistant As Object
        Set assistant = ChatWithTools(messages, tools, provider, model)
        If assistant Is Nothing Then
            RunAgentLoop = log & vbLf & "Error: no/invalid response from the model."
            If pending.Count > 0 Then RunAgentLoop = RunAgentLoop & vbLf & "(queued changes discarded)"
            Exit Function
        End If

        Dim toolCalls As Object
        Set toolCalls = Nothing
        If assistant.Exists("tool_calls") Then
            If IsObject(assistant("tool_calls")) Then Set toolCalls = assistant("tool_calls")
        End If

        If toolCalls Is Nothing Then
            RunAgentLoop = log & vbLf & vbLf & FinalText(assistant)
            GoTo ApplyPending
        ElseIf toolCalls.Count = 0 Then
            RunAgentLoop = log & vbLf & vbLf & FinalText(assistant)
            GoTo ApplyPending
        End If

        messages.Add assistant

        Dim i As Long
        For i = 1 To toolCalls.Count
            Dim tc As Object
            Set tc = toolCalls(i)
            Dim fname As String
            fname = CStr(tc("function")("name"))

            ' OpenAI returns arguments as a JSON string; Ollama returns an object.
            Dim argsObj As Object
            Set argsObj = ParseToolArgs(tc("function"))

            Dim result As String
            If argsObj Is Nothing Then
                result = "Error: Tool arguments must be a JSON object."
            ElseIf Not allowed.Exists(fname) Then
                result = "Error: Unknown tool: " & fname
            ElseIf IsWriteTool(fname) Then
                ' NB: Set a FRESH dictionary each iteration - "Dim pa As New" would
                ' reuse one instance across write-tools and throw "key already
                ' exists" on the second queued change.
                Dim pa As Dictionary
                Set pa = New Dictionary
                pa("name") = fname
                ' argsObj is an object: without Set, VBA reads the Dictionary's default member
                ' Item() with no key and raises error 449, "Argument not optional".
                Set pa("args") = argsObj
                pending.Add pa
                result = "Queued " & fname & " for approval (not applied yet)."
            Else
                result = ExecTool(fname, argsObj)
            End If

            log = log & vbLf & "- " & fname & " -> " & Left$(result, 140)
            If nativeOllama Then
                messages.Add ToolMsg(fname, result, True)
            Else
                messages.Add ToolMsg(CStr(tc("id")), result)
            End If
        Next i
    Next iStep

    RunAgentLoop = log & vbLf & vbLf & "Stopped: reached the step limit."

ApplyPending:
    If pending.Count > 0 Then
        Dim summary As String, j As Long
        Dim pd As Object
        For j = 1 To pending.Count
            Set pd = pending(j)
            summary = summary & "- " & CStr(pd("name")) & "(" & Left$(ArgsPreview(pd("args")), 80) & ")" & vbLf
        Next j
        ' VBA's Or doesn't short-circuit: ask only when not auto-applying, or the prompt shows anyway.
        Dim applyNow As Boolean
        applyNow = autoApply
        If Not applyNow Then
            applyNow = (MsgBox("Apply these " & pending.Count & " change(s)?" & vbLf & vbLf & summary, _
                        vbYesNo + vbQuestion, "LLM Agent") = vbYes)
        End If
        If applyNow Then
            For j = 1 To pending.Count
                Set pd = pending(j)
                Dim r As String
                r = ExecTool(CStr(pd("name")), pd("args"))
                RunAgentLoop = RunAgentLoop & vbLf & "applied " & CStr(pd("name")) & " -> " & Left$(r, 80)
            Next j
        Else
            RunAgentLoop = RunAgentLoop & vbLf & "(changes not applied)"
        End If
    End If
    Exit Function

Fail:
    RunAgentLoop = "Error: " & Err.Description
End Function

' One turn: send messages + tools, return the assistant message object (with
' content and/or tool_calls), or Nothing on error.
Public Function ChatWithTools(messages As Collection, tools As Collection, _
                              Optional provider As String = "", Optional model As String = "") As Object
    On Error GoTo Fail

    EnsureConfig
    If provider = "" Then provider = CurrentProvider
    If model = "" Then model = CurrentModel
    provider = LCase(Trim(provider))

    Dim baseURL As String, apiKey As String, endpoint As String
    baseURL = GetBaseURL(provider)
    apiKey = GetAPIKey(provider)
    If baseURL = "" Then Set ChatWithTools = Nothing: Exit Function
    If apiKey = "" And provider <> "ollama" Then Set ChatWithTools = Nothing: Exit Function

    Dim root As New Dictionary
    root.Add "model", model
    root.Add "messages", messages
    root.Add "tools", tools
    If provider = "ollama" Then
        root.Add "stream", False
    Else
        root.Add "tool_choice", "auto"
    End If

    Select Case provider
        Case "ollama": endpoint = baseURL & "/api/chat"
        Case Else: endpoint = baseURL & "/chat/completions"
    End Select

    Dim client As IHttpClient
    Set client = modHttp.CreateHttpClient()
    Dim response As String
    response = client.PostJson(endpoint, JsonConverter.ConvertToJson(root), apiKey, provider)
    If Left$(response, 6) = "Error:" Then Set ChatWithTools = Nothing: Exit Function

    Dim resp As Object
    Set resp = JsonConverter.ParseJson(response)
    If resp.Exists("error") Then Set ChatWithTools = Nothing: Exit Function

    Dim assistant As Object
    If provider = "ollama" Then
        Set assistant = resp("message")
    Else
        Set assistant = resp("choices")(1)("message")
    End If
    If Not ValidAssistantMessage(assistant, provider = "ollama") Then GoTo Fail
    Set ChatWithTools = assistant
    Exit Function
Fail:
    Set ChatWithTools = Nothing
End Function

' Validate the whole turn before running any tool (even a valid earlier call).
Private Function ValidAssistantMessage(ByVal assistant As Object, ByVal nativeOllama As Boolean) As Boolean
    On Error GoTo Invalid
    If TypeName(assistant) <> "Dictionary" Then Exit Function
    If CStr(assistant("role")) <> "assistant" Then Exit Function
    Dim calls As Object
    If assistant.Exists("tool_calls") Then
        If IsObject(assistant("tool_calls")) Then
            Set calls = assistant("tool_calls")
            If TypeName(calls) <> "Collection" Then Exit Function
        ElseIf Not IsNull(assistant("tool_calls")) Then
            Exit Function
        End If
    End If
    If Not calls Is Nothing Then
        Dim i As Long, tc As Object, fn As Object
        For i = 1 To calls.Count
            Set tc = calls(i)
            Set fn = tc("function")
            If VarType(fn("name")) <> vbString Then Exit Function
            If Trim$(CStr(fn("name"))) = "" Then Exit Function
            If Not nativeOllama Then
                If VarType(tc("id")) <> vbString Then Exit Function
                If Trim$(CStr(tc("id"))) = "" Then Exit Function
            End If
        Next i
        If calls.Count > 0 Then ValidAssistantMessage = True: Exit Function
    End If
    If assistant.Exists("content") Then
        ValidAssistantMessage = (VarType(assistant("content")) = vbString)
    End If
    Exit Function
Invalid:
    ValidAssistantMessage = False
End Function

' ---- tool schemas -----------------------------------------------------------

Public Function GetAgentTools() As Collection
    Dim t As New Collection
    Dim props As Dictionary

    Set props = New Dictionary
    props.Add "address", StrProp("A1-style range, e.g. Sheet1!B2:B10")
    t.Add ToolDef("read_range", "Read the values of a range in A1 notation.", ObjSchema(props, ReqArr("address")))

    t.Add ToolDef("get_selection", "Get the address and values of the current selection.", ObjSchema(New Dictionary, Nothing))
    t.Add ToolDef("list_sheets", "List the worksheet names.", ObjSchema(New Dictionary, Nothing))

    Set props = New Dictionary
    props.Add "address", StrProp("top-left cell/range")
    props.Add "values", ArrProp("2D array of values")
    t.Add ToolDef("write_range", "Write a 2D array of values starting at a top-left cell (resizes to fit).", ObjSchema(props, ReqArr2("address", "values")))

    Set props = New Dictionary
    props.Add "address", StrProp("range to fill")
    props.Add "formula", StrProp("e.g. =A2*B2")
    t.Add ToolDef("write_formula", "Fill a range with a formula (relative refs adjust per cell).", ObjSchema(props, ReqArr2("address", "formula")))

    Set props = New Dictionary
    props.Add "address", StrProp("range to format")
    props.Add "fill", StrProp("background hex, e.g. #FFEB9C")
    props.Add "fontColor", StrProp("font hex")
    props.Add "bold", BoolProp()
    props.Add "italic", BoolProp()
    props.Add "numberFormat", StrProp("e.g. 0.00")
    t.Add ToolDef("set_format", "Format a range: fill, font color, bold, italic, number format.", ObjSchema(props, ReqArr("address")))

    Set props = New Dictionary
    props.Add "name", StrProp("new sheet name")
    t.Add ToolDef("add_worksheet", "Add a new worksheet.", ObjSchema(props, ReqArr("name")))

    Set props = New Dictionary
    props.Add "address", StrProp("A1 range holding the chart data (include headers)")
    props.Add "chartType", StrProp("ColumnClustered, BarClustered, Line, Pie, XYScatter, or Area")
    props.Add "title", StrProp("optional chart title")
    t.Add ToolDef("create_chart", "Create a chart from a data range.", ObjSchema(props, ReqArr2("address", "chartType")))

    ' Same vocabulary as officejs/src/excelTools.ts, so steering recipes and the
    ' model's tool habits carry over between the two editions.
    Set props = New Dictionary
    props.Add "address", StrProp("A1 cell/range, optionally Sheet1!A1:B2")
    props.Add "format", StrProp("Excel format code")
    t.Add ToolDef("set_number_format", "Apply an Excel number format to a range, e.g. #,##0.00, 0.0%, DD.MM.YYYY.", ObjSchema(props, ReqArr2("address", "format")))

    Set props = New Dictionary
    props.Add "address", StrProp("")
    props.Add "center", BoolProp()
    t.Add ToolDef("merge_cells", "Merge a range into one cell; optionally centre the result (default true).", ObjSchema(props, ReqArr("address")))

    Set props = New Dictionary
    props.Add "address", StrProp("")
    t.Add ToolDef("unmerge_cells", "Split a merged range back into individual cells.", ObjSchema(props, ReqArr("address")))

    Set props = New Dictionary
    props.Add "column", StrProp("Column letter, e.g. B")
    props.Add "width", NumProp("")
    props.Add "unit", StrProp("chars | points | px")
    props.Add "sheet", StrProp("")
    t.Add ToolDef("set_column_width", "Set a column width. Units: chars (default), points, or px.", ObjSchema(props, ReqArr2("column", "width")))

    Set props = New Dictionary
    props.Add "row", NumProp("1-based row number")
    props.Add "height", NumProp("")
    props.Add "unit", StrProp("points | px")
    props.Add "sheet", StrProp("")
    t.Add ToolDef("set_row_height", "Set a row height in points (default) or px.", ObjSchema(props, ReqArr2("row", "height")))

    t.Add ToolDef("recalculate", "Force a full workbook recalculation.", ObjSchema(New Dictionary, Nothing))

    Set props = New Dictionary
    props.Add "from", StrProp("")
    props.Add "to", StrProp("")
    t.Add ToolDef("rename_worksheet", "Rename an existing worksheet.", ObjSchema(props, ReqArr2("from", "to")))

    Set props = New Dictionary
    Dim taskProp As New Dictionary
    taskProp.Add "type", "object"
    taskProp.Add "description", "The task object, or its JSON text"
    props.Add "task", taskProp
    t.Add ToolDef("run_steering", "Run a portable Excel steering task (the same JSON file excel-steer uses): " & _
        "{ops:[{op:set_value|set_formula|format|merge|unmerge|column_width|row_height|add_sheet|rename_sheet|recalculate|assert, ...}]}. " & _
        "Use it to replay a saved recipe exactly instead of issuing many separate edits.", ObjSchema(props, ReqArr("task")))

    Set GetAgentTools = t
End Function

Public Function IsWriteTool(fname As String) As Boolean
    Select Case fname
        Case "write_range", "write_formula", "set_format", "add_worksheet", "create_chart", _
             "set_number_format", "merge_cells", "unmerge_cells", "set_column_width", "set_row_height", _
             "recalculate", "rename_worksheet", "run_steering": IsWriteTool = True
        Case Else: IsWriteTool = False
    End Select
End Function

' ---- tool execution (native Excel) ------------------------------------------

Private Function ExecTool(fname As String, args As Object) As String
    On Error GoTo Fail
    If Not mMcpNames Is Nothing Then
        If mMcpNames.Exists(fname) Then
            ExecTool = modMcp.McpCallTool(modMcp.McpUrl, fname, args, modMcp.McpToken)
            Exit Function
        End If
    End If
    Select Case fname
        Case "read_range": ExecTool = Tool_ReadRange(CStr(args("address")))
        Case "get_selection": ExecTool = Tool_GetSelection()
        Case "list_sheets": ExecTool = Tool_ListSheets()
        Case "write_range": ExecTool = Tool_WriteRange(CStr(args("address")), args("values"))
        Case "write_formula": ExecTool = Tool_WriteFormula(CStr(args("address")), CStr(args("formula")))
        Case "set_format": ExecTool = Tool_SetFormat(args)
        Case "add_worksheet": ExecTool = Tool_AddWorksheet(CStr(args("name")))
        Case "create_chart": ExecTool = Tool_CreateChart(CStr(args("address")), CStr(args("chartType")), IIf(args.Exists("title"), CStr(args("title")), ""))
        Case "set_number_format"
            ExecTool = Tool_SetNumberFormat(ArgText(args, "address"), ArgText(args, "format"))
        Case "merge_cells"
            ExecTool = modSteering.MergeRange(RangeFromAddress(ArgText(args, "address")), ArgFlag(args, "center", True))
        Case "unmerge_cells"
            ExecTool = Tool_Unmerge(ArgText(args, "address"))
        Case "set_column_width"
            ExecTool = Tool_SetColumnWidth(args)
        Case "set_row_height"
            ExecTool = Tool_SetRowHeight(args)
        Case "recalculate"
            Application.CalculateFull
            ExecTool = "Recalculated the workbook."
        Case "rename_worksheet"
            ExecTool = Tool_RenameWorksheet(ArgText(args, "from"), ArgText(args, "to"))
        Case "run_steering"
            If Not args.Exists("task") Then Err.Raise 5, "run_steering", "Missing argument: task"
            ExecTool = modSteering.RunSteeringTask(args("task"))
        Case Else: ExecTool = "Unknown tool: " & fname
    End Select
    Exit Function
Fail:
    ExecTool = "Error: " & Err.Description
End Function

Private Function RangeFromAddress(addr As String) As Range
    Dim bang As Long
    bang = InStr(addr, "!")
    If bang > 0 Then
        Dim sn As String
        sn = Replace(Left$(addr, bang - 1), "'", "")
        Set RangeFromAddress = Application.ActiveWorkbook.Worksheets(sn).Range(Mid$(addr, bang + 1))
    Else
        Set RangeFromAddress = Application.ActiveSheet.Range(addr)
    End If
End Function

Private Function Tool_ReadRange(addr As String) As String
    Dim rng As Range
    Set rng = RangeFromAddress(addr)
    Tool_ReadRange = rng.Address(False, False) & " = " & RangeValuesToJson(rng)
End Function

Private Function Tool_GetSelection() As String
    If TypeName(Application.Selection) <> "Range" Then Tool_GetSelection = "No range selected.": Exit Function
    Dim rng As Range
    Set rng = Application.Selection
    Tool_GetSelection = "Selection " & rng.Address(False, False) & " = " & RangeValuesToJson(rng)
End Function

Private Function Tool_ListSheets() As String
    Dim s As String, ws As Worksheet
    For Each ws In Application.ActiveWorkbook.Worksheets
        s = s & IIf(s <> "", ", ", "") & ws.Name
    Next ws
    Tool_ListSheets = "Sheets: " & s
End Function

Private Function Tool_WriteRange(addr As String, values As Variant) As String
    Dim arr2 As Variant
    arr2 = CollectionTo2DArray(values)
    If IsEmpty(arr2) Then Tool_WriteRange = "No values to write.": Exit Function
    Dim rows As Long, cols As Long
    rows = UBound(arr2, 1)
    cols = UBound(arr2, 2)
    If rows = 0 Or cols = 0 Then Tool_WriteRange = "No values to write.": Exit Function
    Dim rng As Range
    Set rng = RangeFromAddress(addr).Resize(rows, cols)
    rng.value = arr2
    Tool_WriteRange = "Wrote " & rows & "x" & cols & " to " & rng.Address(False, False)
End Function

Private Function Tool_WriteFormula(addr As String, formula As String) As String
    Dim rng As Range
    Set rng = RangeFromAddress(addr)
    rng.formula = formula
    Tool_WriteFormula = "Set formula " & formula & " on " & rng.Address(False, False)
End Function

Private Function Tool_SetFormat(args As Object) As String
    Dim rng As Range
    Set rng = RangeFromAddress(CStr(args("address")))
    If args.Exists("fill") Then rng.Interior.Color = HexToColor(CStr(args("fill")))
    If args.Exists("fontColor") Then rng.Font.Color = HexToColor(CStr(args("fontColor")))
    If args.Exists("bold") Then rng.Font.Bold = ToBool(args("bold"))
    If args.Exists("italic") Then rng.Font.Italic = ToBool(args("italic"))
    If args.Exists("numberFormat") Then rng.NumberFormat = CStr(args("numberFormat"))
    Tool_SetFormat = "Formatted " & rng.Address(False, False)
End Function

Private Function Tool_AddWorksheet(wsName As String) As String
    Dim ws As Worksheet
    Set ws = Application.ActiveWorkbook.Worksheets.Add
    ws.Name = wsName
    Tool_AddWorksheet = "Added worksheet '" & ws.Name & "'"
End Function

Private Function Tool_CreateChart(addr As String, chartType As String, title As String) As String
    Dim rng As Range
    Set rng = RangeFromAddress(addr)
    Dim ws As Worksheet
    Set ws = rng.Worksheet
    Dim ch As ChartObject
    Set ch = ws.ChartObjects.Add(Left:=rng.Left + rng.Width + 10, Top:=rng.Top, Width:=360, Height:=240)
    ch.Chart.SetSourceData Source:=rng
    ch.Chart.chartType = ResolveVbaChartType(chartType)
    If title <> "" Then
        ch.Chart.HasTitle = True
        ch.Chart.ChartTitle.text = title
    End If
    Tool_CreateChart = "Created " & chartType & " chart from " & rng.Address(False, False)
End Function

Private Function Tool_SetNumberFormat(addr As String, fmt As String) As String
    Dim rng As Range
    Set rng = RangeFromAddress(addr)
    rng.NumberFormat = fmt
    Tool_SetNumberFormat = "Applied number format " & fmt & " to " & rng.Address(False, False)
End Function

Private Function Tool_Unmerge(addr As String) As String
    Dim rng As Range
    Set rng = RangeFromAddress(addr)
    rng.UnMerge
    Tool_Unmerge = "Unmerged " & rng.Address(False, False)
End Function

Private Function Tool_SetColumnWidth(args As Object) As String
    Dim col As String, unit As String, widthValue As Double, sheetName As String
    col = ArgText(args, "column")
    widthValue = ArgNumber(args, "width")
    If Not (widthValue > 0) Then Err.Raise 5, "set_column_width", "width must be positive."
    unit = ArgOptional(args, "unit")
    If unit <> "points" And unit <> "px" Then unit = "chars"
    sheetName = ArgOptional(args, "sheet")
    modSteering.SetColumnWidthPoints SheetOrActive(sheetName), col, widthValue, unit
    Tool_SetColumnWidth = "Set column " & col & IIf(sheetName <> "", " on " & sheetName, "") & _
        " to " & modSteering.ScalarText(widthValue) & " " & unit & "."
End Function

Private Function Tool_SetRowHeight(args As Object) As String
    Dim rowNum As Double, heightValue As Double, unit As String, sheetName As String
    rowNum = ArgNumber(args, "row")
    If rowNum < 1 Or rowNum <> Int(rowNum) Or rowNum > 1048576 Then Err.Raise 5, "set_row_height", "row must be a 1-based row number."
    heightValue = ArgNumber(args, "height")
    If Not (heightValue > 0) Then Err.Raise 5, "set_row_height", "height must be positive."
    unit = ArgOptional(args, "unit")
    If unit <> "px" Then unit = "points"
    sheetName = ArgOptional(args, "sheet")
    SheetOrActive(sheetName).rows(CLng(rowNum)).RowHeight = modSteering.RowHeightToPoints(heightValue, unit)
    Tool_SetRowHeight = "Set row " & CLng(rowNum) & IIf(sheetName <> "", " on " & sheetName, "") & _
        " to " & modSteering.ScalarText(modSteering.RowHeightToPoints(heightValue, unit)) & " pt."
End Function

Private Function Tool_RenameWorksheet(fromName As String, toName As String) As String
    Application.ActiveWorkbook.Worksheets(fromName).Name = toName
    Tool_RenameWorksheet = "Renamed """ & fromName & """ to """ & toName & """."
End Function

Private Function SheetOrActive(ByVal sheetName As String) As Worksheet
    If sheetName = "" Then
        Set SheetOrActive = Application.ActiveSheet
    Else
        Set SheetOrActive = Application.ActiveWorkbook.Worksheets(sheetName)
    End If
End Function

' -- tool argument readers: a missing or mistyped required argument is an error
'    the model sees, never a silent default --

Private Function ArgText(args As Object, ByVal key As String) As String
    If args.Exists(key) Then
        If Not IsObject(args(key)) Then
            If Not IsNull(args(key)) Then ArgText = Trim$(CStr(args(key)))
        End If
    End If
    If ArgText = "" Then Err.Raise 5, "agent", "Missing argument: " & key
End Function

Private Function ArgOptional(args As Object, ByVal key As String) As String
    If Not args.Exists(key) Then Exit Function
    If IsObject(args(key)) Then Exit Function
    If IsNull(args(key)) Then Exit Function
    ArgOptional = Trim$(CStr(args(key)))
End Function

Private Function ArgNumber(args As Object, ByVal key As String) As Double
    If args.Exists(key) Then
        If Not IsObject(args(key)) Then
            Select Case VarType(args(key))
                Case vbDouble, vbLong, vbInteger, vbSingle, vbCurrency, vbDecimal
                    ArgNumber = CDbl(args(key))
                    Exit Function
                Case vbString
                    ' Models sometimes quote numbers; Val is locale-independent.
                    If Trim$(args(key)) Like "*#*" And Not Trim$(args(key)) Like "*[!0-9.+-]*" Then
                        ArgNumber = Val(args(key))
                        Exit Function
                    End If
            End Select
        End If
    End If
    Err.Raise 5, "agent", "Argument must be a number: " & key
End Function

Private Function ArgFlag(args As Object, ByVal key As String, ByVal defaultValue As Boolean) As Boolean
    ArgFlag = defaultValue
    If Not args.Exists(key) Then Exit Function
    If IsObject(args(key)) Then Exit Function
    If IsNull(args(key)) Then Exit Function
    ArgFlag = ToBool(args(key))
End Function

' Map a loose chart-type name to an XlChartType. Column is the safe default.
Private Function ResolveVbaChartType(ByVal t As String) As Long
    Dim k As String, i As Long, ch As String
    k = LCase$(Trim$(t))
    Dim clean As String
    For i = 1 To Len(k)
        ch = Mid$(k, i, 1)
        If ch >= "a" And ch <= "z" Then clean = clean & ch
    Next i
    Select Case clean
        Case "bar", "barclustered": ResolveVbaChartType = xlBarClustered
        Case "line": ResolveVbaChartType = xlLine
        Case "pie": ResolveVbaChartType = xlPie
        Case "scatter", "xyscatter": ResolveVbaChartType = xlXYScatter
        Case "area": ResolveVbaChartType = xlArea
        Case Else: ResolveVbaChartType = xlColumnClustered
    End Select
End Function

' ---- helpers ----------------------------------------------------------------

Public Function MsgDict(role As String, content As String) As Object
    Dim d As New Dictionary
    d.Add "role", role
    d.Add "content", content
    Set MsgDict = d
End Function

Private Function ToolMsg(ByVal callRef As String, ByVal content As String, Optional ByVal nativeOllama As Boolean = False) As Object
    Dim d As New Dictionary
    d.Add "role", "tool"
    If nativeOllama Then
        d.Add "tool_name", callRef
    Else
        d.Add "tool_call_id", callRef
    End If
    d.Add "content", content
    Set ToolMsg = d
End Function

Private Function FinalText(assistant As Object) As String
    If assistant.Exists("content") Then
        If Not IsNull(assistant("content")) Then FinalText = StripThink(CStr(assistant("content")))
    End If
    If FinalText = "" Then FinalText = "(done)"
End Function

Private Function ParseToolArgs(ByVal fn As Object) As Object
    On Error GoTo Fail
    Dim args As Object
    If Not fn.Exists("arguments") Then Exit Function
    If IsObject(fn("arguments")) Then
        Set args = fn("arguments")
    ElseIf VarType(fn("arguments")) = vbString Then
        Set args = JsonConverter.ParseJson(CStr(fn("arguments")))
    Else
        Exit Function
    End If
    If TypeName(args) = "Dictionary" Then Set ParseToolArgs = args
    Exit Function
Fail:
    Set ParseToolArgs = Nothing
End Function

Private Function ArgsPreview(ByVal args As Variant) As String
    On Error Resume Next
    If IsObject(args) Then
        If args Is Nothing Then ArgsPreview = "{}" Else ArgsPreview = JsonConverter.ConvertToJson(args)
    Else
        ArgsPreview = CStr(args)
    End If
End Function

' Convert a JsonConverter array (Collection of rows/values) to a 2D array.
Public Function CollectionTo2DArray(v As Variant) As Variant
    Dim rows As Long, cols As Long, r As Long, c As Long
    Dim nested As Boolean
    If TypeName(v) <> "Collection" Then
        Err.Raise 5, "CollectionTo2DArray", "values must be an array."
    End If
    rows = v.Count
    If rows = 0 Then Exit Function
    nested = IsObject(v(1))

    If nested Then
        If TypeName(v(1)) <> "Collection" Then
            Err.Raise 5, "CollectionTo2DArray", "values must contain arrays of cells."
        End If
        cols = v(1).Count
        Dim rowc As Object
        ' Validate the entire shape before allocating or touching the worksheet.
        For r = 1 To rows
            If TypeName(v(r)) <> "Collection" Then
                Err.Raise 5, "CollectionTo2DArray", "values must contain arrays of cells."
            End If
            Set rowc = v(r)
            If rowc.Count <> cols Then
                Err.Raise 5, "CollectionTo2DArray", "values must be rectangular."
            End If
            For c = 1 To cols
                If IsObject(rowc(c)) Then Err.Raise 5, "CollectionTo2DArray", "cells must be scalar."
            Next c
        Next r
        If cols = 0 Then Exit Function
        Dim arr() As Variant
        ReDim arr(1 To rows, 1 To cols)
        For r = 1 To rows
            Set rowc = v(r)
            For c = 1 To cols
                arr(r, c) = rowc(c)
            Next c
        Next r
        CollectionTo2DArray = arr
    Else
        ' Preserve the existing single-row shorthand.
        cols = rows
        Dim a2() As Variant
        ReDim a2(1 To 1, 1 To cols)
        For c = 1 To cols
            If IsObject(v(c)) Then Err.Raise 5, "CollectionTo2DArray", "cells must be scalar."
            a2(1, c) = v(c)
        Next c
        CollectionTo2DArray = a2
    End If
End Function

Private Function RangeValuesToJson(rng As Range) As String
    Dim v As Variant
    v = rng.value
    Dim outer As New Collection
    If IsArray(v) Then
        Dim r As Long, c As Long
        For r = 1 To UBound(v, 1)
            ' Each row must have its own object; As New would reuse the collection.
            Dim row As Collection
            Set row = New Collection
            For c = 1 To UBound(v, 2)
                row.Add v(r, c)
            Next c
            outer.Add row
        Next r
    Else
        Dim row2 As New Collection
        row2.Add v
        outer.Add row2
    End If
    RangeValuesToJson = JsonConverter.ConvertToJson(outer)
End Function

Public Function HexToColor(hex As String) As Long
    Dim h As String
    h = Replace(hex, "#", "")
    If Len(h) >= 6 Then
        HexToColor = RGB(CLng("&H" & Mid$(h, 1, 2)), CLng("&H" & Mid$(h, 3, 2)), CLng("&H" & Mid$(h, 5, 2)))
    Else
        HexToColor = 0
    End If
End Function

Public Function ToBool(v As Variant) As Boolean
    If VarType(v) = vbBoolean Then
        ToBool = v
    Else
        ToBool = (LCase$(Trim$(CStr(v))) = "true")
    End If
End Function

' -- tiny JSON-schema builders --

Private Function ToolDef(fname As String, desc As String, params As Object) As Object
    Dim d As New Dictionary
    d.Add "type", "function"
    Dim f As New Dictionary
    f.Add "name", fname
    f.Add "description", desc
    f.Add "parameters", params
    d.Add "function", f
    Set ToolDef = d
End Function

Private Function ObjSchema(props As Object, required As Object) As Object
    Dim s As New Dictionary
    s.Add "type", "object"
    s.Add "properties", props
    If Not required Is Nothing Then s.Add "required", required
    Set ObjSchema = s
End Function

Private Function StrProp(desc As String) As Object
    Dim p As New Dictionary
    p.Add "type", "string"
    If desc <> "" Then p.Add "description", desc
    Set StrProp = p
End Function

Private Function BoolProp() As Object
    Dim p As New Dictionary
    p.Add "type", "boolean"
    Set BoolProp = p
End Function

Private Function NumProp(desc As String) As Object
    Dim p As New Dictionary
    p.Add "type", "number"
    If desc <> "" Then p.Add "description", desc
    Set NumProp = p
End Function

Private Function ArrProp(desc As String) As Object
    Dim p As New Dictionary
    p.Add "type", "array"
    If desc <> "" Then p.Add "description", desc
    Set ArrProp = p
End Function

Private Function ReqArr(a As String) As Collection
    Dim c As New Collection
    c.Add a
    Set ReqArr = c
End Function

Private Function ReqArr2(a As String, b As String) As Collection
    Dim c As New Collection
    c.Add a
    c.Add b
    Set ReqArr2 = c
End Function
