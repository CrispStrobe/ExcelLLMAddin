Attribute VB_Name = "modTests"
' modTests: self-contained test harness for the LLM add-in.
'
' Run interactively: put the cursor in RunAllTests and press F5, or call
' RunAllTests from the Immediate window (?RunAllTests(True)).
' Run headless (CI): Application.Run "RunAllTests", False  -> returns fail count
' and writes a JUnit XML report next to the workbook / in the temp dir.
'
' The tests need NO network and NO real provider: MockHttpClient is injected via
' modHttp.SetHttpClientForTest, so the full build-request -> parse-response
' pipeline runs deterministically. Expected non-ASCII values are built with
' ChrW so this source file stays pure ASCII and imports identically everywhere.
Option Explicit

Private mPass As Long
Private mFail As Long
Private mLog As String
Private mXml As String

' ---- entry point ------------------------------------------------------------

Public Function RunAllTests(Optional ByVal showUI As Boolean = True) As Long
    mPass = 0: mFail = 0: mLog = "": mXml = ""

    Dim savedProvider As String, savedModel As String, savedKey As String
    savedProvider = CurrentProvider
    savedModel = CurrentModel
    savedKey = OPENAI_API_KEY

    On Error GoTo UnexpectedError

    ' Deterministic config so EnsureConfig never reads a real file or the network.
    Call InitializeDefaults
    CurrentProvider = "ollama"
    CurrentModel = "test-model"
    OPENAI_API_KEY = "sk-test"

    ' --- pure UTF-8 layer ---
    Test_Utf8_Ascii
    Test_Utf8_Umlauts
    Test_Utf8_DecodeTwoByte
    Test_Utf8_Astral
    Test_Utf8_Empty
    Test_Utf8_LoneSurrogate

    ' --- request building ---
    Test_BuildBody_RoundTrip
    Test_Endpoints
    Test_Config_DefaultBaseURL

    ' --- response parsing via prompt() ---
    Test_Prompt_Ollama
    Test_Prompt_OpenAI
    Test_Prompt_UnicodeEscape
    Test_Prompt_EmbeddedEscapes
    Test_Prompt_ErrorObject
    Test_Prompt_ErrorString
    Test_Prompt_TransportError

    ' --- model listing ---
    Test_ListModels_Ollama
    Test_ListModels_OpenAI

    ' --- caching ---
    Test_Cache_HitAvoidsSecondCall
    Test_Cache_DifferentInputsMiss
    Test_Cache_ErrorsNotCached

    ' --- task functions (modTasks) ---
    Test_Task_Helpers
    Test_Task_Classify
    Test_Task_Extract
    Test_Task_List
    Test_Task_Fields
    Test_Task_TolerantArray
    Test_Task_Tag
    Test_Task_Edit
    Test_Task_Formula
    Test_Task_Table
    Test_Task_Fill
    Test_Task_Vision
    Test_Task_ImageGuards
    Test_Task_Recall
    Test_Task_Cosine
    Test_Task_Embed
    Test_Task_EmbedBatch

    ' --- agent (modAgent) ---
    Test_Agent_Tools
    Test_Agent_2DArray
    Test_Agent_InvalidArrays
    Test_Agent_HexBool
    Test_Agent_ChatWithTools
    Test_Agent_QueueWrites
    Test_Agent_NativeOllama
    Test_Agent_RejectMalformedCalls

    ' --- MCP client (modMcp) ---
    Test_Mcp_ParseRpc
    Test_Mcp_ListTools
    Test_Mcp_AgentNameCollisions
    Test_Mcp_CallTool

    ' --- steering recipes (modSteering) ---
    Test_Steering_A1
    Test_Steering_Normalize
    Test_Steering_Rejects
    Test_Steering_Units
    Test_Steering_Run
    Test_Agent_SteeringTools

    ' --- validation guards ---
    Test_Prompt_MissingApiKey
    GoTo Cleanup

UnexpectedError:
    RecordResult "harness/unexpected runtime error", False, CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup

Cleanup:
    On Error GoTo 0
    modHttp.ResetHttpClient
    CurrentProvider = savedProvider
    CurrentModel = savedModel
    OPENAI_API_KEY = savedKey

    Dim summary As String
    summary = "Tests run: " & (mPass + mFail) & "   PASS: " & mPass & "   FAIL: " & mFail
    Debug.Print String(60, "=")
    Debug.Print mLog
    Debug.Print summary
    Debug.Print String(60, "=")

    WriteJUnit summary

    If showUI Then
        MsgBox summary, IIf(mFail = 0, vbInformation, vbExclamation), "ExcelLLM Test Results"
    End If

    RunAllTests = mFail
End Function

' ---- UTF-8 unit tests -------------------------------------------------------

Private Sub Test_Utf8_Ascii()
    AssertEqual "utf8/ascii round-trip", "Hello, world! 123", Utf8RoundTrip("Hello, world! 123")
End Sub

Private Sub Test_Utf8_Umlauts()
    ' "Gruesse Cafe" with real umlauts, built ASCII-safe.
    Dim s As String
    s = "Gr" & ChrW$(252) & ChrW$(223) & "e Caf" & ChrW$(233) & " " & _
        ChrW$(196) & ChrW$(214) & ChrW$(220)   ' AE OE UE
    AssertEqual "utf8/umlaut round-trip", s, Utf8RoundTrip(s)
End Sub

Private Sub Test_Utf8_DecodeTwoByte()
    ' 0xC3 0xA4 is UTF-8 for U+00E4 (a-umlaut).
    Dim b(0 To 1) As Byte
    b(0) = &HC3: b(1) = &HA4
    AssertEqual "utf8/decode 2-byte", ChrW$(&HE4), Utf8BytesToString(b)
End Sub

Private Sub Test_Utf8_Astral()
    ' 0xF0 0x9F 0x98 0x80 is UTF-8 for U+1F600 (grinning face).
    Dim b(0 To 3) As Byte
    b(0) = &HF0: b(1) = &H9F: b(2) = &H98: b(3) = &H80
    Dim emoji As String
    emoji = Utf8BytesToString(b)
    AssertEqual "utf8/astral decodes to surrogate pair (len 2)", "2", CStr(Len(emoji))
    AssertEqual "utf8/astral round-trip", emoji, Utf8RoundTrip(emoji)
End Sub

Private Sub Test_Utf8_Empty()
    AssertEqual "utf8/empty round-trip", "", Utf8RoundTrip("")
End Sub

Private Sub Test_Utf8_LoneSurrogate()
    ' A lone (unpaired) high surrogate must encode to U+FFFD, symmetric with the
    ' decoder. ChrW$(-10240) is code unit U+D800; ChrW$(-3) is U+FFFD.
    Dim loneHigh As String
    loneHigh = ChrW$(-10240)
    AssertEqual "utf8/lone surrogate -> U+FFFD", ChrW$(-3), Utf8RoundTrip(loneHigh)
End Sub

' ---- request building -------------------------------------------------------

Private Sub Test_BuildBody_RoundTrip()
    ' A prompt full of characters that naive escaping breaks: quotes, newline,
    ' umlaut, and an astral emoji. It must survive serialize -> parse intact.
    Dim b(0 To 3) As Byte
    b(0) = &HF0: b(1) = &H9F: b(2) = &H98: b(3) = &H80
    Dim emoji As String: emoji = Utf8BytesToString(b)

    Dim userText As String
    userText = "He said " & Chr$(34) & "hi" & Chr$(34) & vbLf & _
               "Gr" & ChrW$(252) & ChrW$(223) & "e " & emoji & " C:\path"

    Dim mock As MockHttpClient
    Set mock = InstallMock("{""message"":{""content"":""ok""}}")
    prompt userText, "ollama", "test-model"

    Dim root As Object, messages As Object, userMsg As Object
    Set root = JsonConverter.ParseJson(mock.LastBody)
    Set messages = root("messages")
    Set userMsg = messages(2)

    AssertEqual "body/model preserved", "test-model", CStr(root("model"))
    AssertEqual "body/stream flag for ollama", "False", CStr(root("stream"))
    AssertEqual "body/user content round-trips through JSON", userText, CStr(userMsg("content"))
End Sub

Private Sub Test_Endpoints()
    Dim mock As MockHttpClient

    Set mock = InstallMock("{""message"":{""content"":""ok""}}")
    prompt "x", "ollama", "test-model"
    AssertTrue "endpoint/ollama uses /api/chat", (InStr(mock.LastUrl, "/api/chat") > 0)

    Set mock = InstallMock("{""choices"":[{""message"":{""content"":""ok""}}]}")
    prompt "x", "openai", "gpt-4o-mini"
    AssertTrue "endpoint/openai uses /chat/completions", (InStr(mock.LastUrl, "/chat/completions") > 0)
    AssertEqual "endpoint/openai sends bearer key", "sk-test", mock.LastApiKey
End Sub

Private Sub Test_Config_DefaultBaseURL()
    ' DefaultBaseURL is generated from shared/providers.json; GetBaseURL falls
    ' back to it for every provider without a user-configurable URL.
    AssertEqual "config/default url openai", "https://api.openai.com/v1", DefaultBaseURL("openai")
    AssertEqual "config/default url case + space insensitive", "https://api.groq.com/openai/v1", DefaultBaseURL(" Groq ")
    AssertEqual "config/default url unknown is empty", "", DefaultBaseURL("no-such-provider")
    AssertEqual "config/GetBaseURL extra provider", "https://router.requesty.ai/v1", GetBaseURL("requesty")
    AssertEqual "config/GetBaseURL unknown is empty", "", GetBaseURL("no-such-provider")
End Sub

' ---- response parsing -------------------------------------------------------

Private Sub Test_Prompt_Ollama()
    InstallMock "{""message"":{""content"":""Hello Excel""},""done"":true}"
    AssertEqual "prompt/ollama basic", "Hello Excel", prompt("hi", "ollama", "test-model")
End Sub

Private Sub Test_Prompt_OpenAI()
    InstallMock "{""choices"":[{""message"":{""role"":""assistant"",""content"":""Hi there""}}]}"
    AssertEqual "prompt/openai basic", "Hi there", prompt("hi", "openai", "gpt-4o-mini")
End Sub

Private Sub Test_Prompt_UnicodeEscape()
    ' \u escapes must be decoded by the JSON parser (the old scanner never did).
    ' Fixture is pure ASCII on purpose: U+00E9 (e-acute) and U+00EF (i-diaeresis).
    InstallMock "{""message"":{""content"":""Caf\u00e9 na\u00efve""}}"
    Dim expected As String
    expected = "Caf" & ChrW$(233) & " na" & ChrW$(239) & "ve"
    AssertEqual "prompt/unicode escape decoded", expected, prompt("x", "ollama", "test-model")
End Sub

Private Sub Test_Prompt_EmbeddedEscapes()
    ' Embedded escaped quotes and newline inside the content string.
    InstallMock "{""message"":{""content"":""Line1\nLine2 \""q\""""}}"
    Dim expected As String
    expected = "Line1" & vbLf & "Line2 " & Chr$(34) & "q" & Chr$(34)
    AssertEqual "prompt/embedded escapes", expected, prompt("x", "ollama", "test-model")
End Sub

Private Sub Test_Prompt_ErrorObject()
    InstallMock "{""error"":{""message"":""invalid api key"",""type"":""auth""}}"
    AssertEqual "prompt/error object", "Error: invalid api key", prompt("x", "openai", "gpt-4o-mini")
End Sub

Private Sub Test_Prompt_ErrorString()
    InstallMock "{""error"":""model not found""}"
    AssertEqual "prompt/error string", "Error: model not found", prompt("x", "ollama", "test-model")
End Sub

Private Sub Test_Prompt_TransportError()
    ' Transport-layer failure surfaces verbatim.
    InstallMock "Error: Timeout - no response from curl"
    AssertEqual "prompt/transport error passthrough", _
        "Error: Timeout - no response from curl", prompt("x", "ollama", "test-model")
End Sub

' ---- model listing ----------------------------------------------------------

Private Sub Test_ListModels_Ollama()
    InstallMock "{""models"":[{""name"":""llama3.2""},{""name"":""mistral""}]}"
    AssertEqual "list/ollama", "llama3.2" & vbCrLf & "mistral", LIST_MODELS("ollama")
End Sub

Private Sub Test_ListModels_OpenAI()
    InstallMock "{""object"":""list"",""data"":[{""id"":""gpt-4o""},{""id"":""gpt-4o-mini""}]}"
    AssertEqual "list/openai", "gpt-4o" & vbCrLf & "gpt-4o-mini", LIST_MODELS("openai")
End Sub

' ---- validation guards ------------------------------------------------------

Private Sub Test_Prompt_MissingApiKey()
    Dim savedKey As String
    savedKey = OPENAI_API_KEY
    OPENAI_API_KEY = ""
    ' No mock needed: it must fail before any HTTP call.
    modHttp.ResetHttpClient
    AssertEqual "guard/missing api key", "Error: No API key for openai", _
        prompt("x", "openai", "gpt-4o-mini")
    OPENAI_API_KEY = savedKey
End Sub

' ---- caching ----------------------------------------------------------------

Private Sub Test_Cache_HitAvoidsSecondCall()
    Dim mock As MockHttpClient
    Set mock = InstallMock("{""message"":{""content"":""cached hi""}}")
    Dim r1 As String, r2 As String
    r1 = prompt("same", "ollama", "test-model")
    r2 = prompt("same", "ollama", "test-model")
    AssertEqual "cache/first result", "cached hi", r1
    AssertEqual "cache/second result matches", "cached hi", r2
    AssertEqual "cache/only one HTTP call", "1", CStr(mock.CallCount)
End Sub

Private Sub Test_Cache_DifferentInputsMiss()
    Dim mock As MockHttpClient
    Set mock = InstallMock("{""message"":{""content"":""x""}}")
    prompt "aaa", "ollama", "test-model"
    prompt "bbb", "ollama", "test-model"
    AssertEqual "cache/distinct prompts both call", "2", CStr(mock.CallCount)
End Sub

Private Sub Test_Cache_ErrorsNotCached()
    Dim mock As MockHttpClient
    Set mock = InstallMock("{""error"":""boom""}")
    prompt "err", "ollama", "test-model"
    prompt "err", "ollama", "test-model"
    AssertEqual "cache/errors retried not cached", "2", CStr(mock.CallCount)
End Sub

' ---- framework --------------------------------------------------------------

Private Sub Test_Task_Helpers()
    Dim c As Collection
    Set c = FlattenToStrings("a, b ,c")
    AssertEqual "task/flatten count", "3", CStr(c.Count)
    AssertEqual "task/flatten trims", "b", c(2)

    Dim cats As New Collection
    cats.Add "Positive": cats.Add "Negative"
    AssertEqual "task/match exact (case-insensitive)", "Positive", MatchCategory("positive", cats)
    AssertEqual "task/match contained", "Negative", MatchCategory("I'd say Negative", cats)

    Dim arr As Collection
    Set arr = ParseJsonStringArray("[""x"",""y"",""z""]")
    AssertEqual "task/parse array count", "3", CStr(arr.Count)
    AssertEqual "task/parse array item", "y", arr(2)
    Set arr = ParseJsonStringArray("```json" & vbLf & "[""a"",""b""]" & vbLf & "```")
    AssertEqual "task/parse array with fence", "a", arr(1)

    Dim items As Collection
    Set items = SplitLinesToItems("1. alpha" & vbLf & "2) beta" & vbLf & "- gamma")
    AssertEqual "task/split lines strips prefixes", "beta", items(2)
End Sub

Private Sub Test_Task_Classify()
    InstallMock "{""message"":{""content"":""Positive""}}"
    AssertEqual "task/classify", "Positive", CLASSIFY("great product", "Positive,Negative", "ollama", "test-model")
End Sub

Private Sub Test_Task_Extract()
    InstallMock "{""message"":{""content"":""   bob@x.com   ""}}"
    AssertEqual "task/extract trims", "bob@x.com", EXTRACT("mail bob@x.com", "the email", "ollama", "test-model")
End Sub

Private Sub Test_Task_List()
    InstallMock "{""message"":{""content"":""[\""red\"",\""green\"",\""blue\""]""}}"
    Dim r As Variant
    r = LIST("primary colors", 0, "ollama", "test-model")
    AssertEqual "task/list first", "red", CStr(r(1, 1))
    AssertEqual "task/list third", "blue", CStr(r(3, 1))
End Sub

Private Sub Test_Task_Fields()
    InstallMock "{""message"":{""content"":""[\""Bob\"",\""bob@x.com\""]""}}"
    Dim r As Variant
    r = FIELDS("Bob bob@x.com", "name,email", "ollama", "test-model")
    AssertEqual "task/fields name", "Bob", CStr(r(1, 1))
    AssertEqual "task/fields email", "bob@x.com", CStr(r(1, 2))
End Sub

Private Sub Test_Task_TolerantArray()
    ' Strict JSON still parses.
    Dim c As Collection
    Set c = ParseJsonStringArray("[""x"",""y""]")
    AssertTrue "task/tolerant strict not nothing", Not (c Is Nothing)
    AssertEqual "task/tolerant strict count", "2", CStr(c.Count)

    ' A trailing comma (common from small models) is repaired, not rejected.
    Dim t As Collection
    Set t = ParseJsonStringArray("[""a"",""b"",]")
    AssertTrue "task/tolerant trailing-comma not nothing", Not (t Is Nothing)
    AssertEqual "task/tolerant trailing-comma count", "2", CStr(t.Count)
    AssertEqual "task/tolerant trailing-comma first", "a", CStr(t(1))
    AssertEqual "task/tolerant trailing-comma second", "b", CStr(t(2))

    ' Trailing comma with whitespace before the bracket, too.
    Dim w As Collection
    Set w = ParseJsonStringArray("[""a"", ""b"" , ]")
    AssertTrue "task/tolerant ws-comma not nothing", Not (w Is Nothing)
    AssertEqual "task/tolerant ws-comma count", "2", CStr(w.Count)
End Sub

Private Sub Test_Task_Tag()
    InstallMock "{""message"":{""content"":""Billing and Feature apply here""}}"
    AssertEqual "task/tag multi-label", "Billing, Feature", TAG("...", "Bug,Billing,Feature", "ollama", "test-model")
    ' Whole-word match: 'debugging' must not trip the 'Bug' label.
    InstallMock "{""message"":{""content"":""about debugging the feature""}}"
    AssertEqual "task/tag whole-word", "Feature", TAG("...", "Bug,Feature", "ollama", "test-model")
End Sub

Private Sub Test_Task_Edit()
    InstallMock "{""message"":{""content"":""  Their house is nice.  ""}}"
    AssertEqual "task/edit trims", "Their house is nice.", EDIT("theyre house is nice", "", "ollama", "test-model")
End Sub

Private Sub Test_Task_Formula()
    ' Model wraps the formula in a code fence; CleanFormula must strip it.
    InstallMock "{""message"":{""content"":""```\n=SUM(A2:A10)\n```""}}"
    AssertEqual "task/formula strips fences", "=SUM(A2:A10)", FORMULA("sum A2:A10", "ollama", "test-model")
    ' Must NOT cut at an inner comparison '=' when the leading '=' is missing.
    InstallMock "{""message"":{""content"":""IF(A1=B1,1,0)""}}"
    AssertEqual "task/formula inner-eq preserved", "=IF(A1=B1,1,0)", FORMULA("compare", "ollama", "test-model")
End Sub

Private Sub Test_Task_Table()
    InstallMock "{""message"":{""content"":""[[\""A\"",\""B\""],[\""1\"",\""2\""]]""}}"
    Dim r As Variant
    r = LLMTABLE("make a table", "ollama", "test-model")
    AssertEqual "task/table header", "A", CStr(r(1, 1))
    AssertEqual "task/table cell", "2", CStr(r(2, 2))
End Sub

Private Sub Test_Task_Fill()
    InstallMock "{""message"":{""content"":""[\""FR\"",\""ES\""]""}}"
    Dim ex(1 To 1, 1 To 2) As Variant
    ex(1, 1) = "Germany": ex(1, 2) = "DE"
    Dim ins(1 To 2, 1 To 1) As Variant
    ins(1, 1) = "France": ins(2, 1) = "Spain"
    Dim r As Variant
    r = FILL(ex, ins, "ollama", "test-model")
    AssertEqual "task/fill FR", "FR", CStr(r(1, 1))
    AssertEqual "task/fill ES", "ES", CStr(r(2, 1))
End Sub

Private Sub Test_Task_Vision()
    ' Exercises the multimodal body builder against the mock client.
    Dim mock As MockHttpClient
    Set mock = InstallMock("{""choices"":[{""message"":{""content"":""A cat.""}}]}")
    Dim out As String
    out = VISION("https://x/cat.png", "what is it?", "openai", "gpt-4o")
    AssertEqual "task/vision content", "A cat.", out
    AssertTrue "task/vision body has image_url", (InStr(mock.LastBody, "image_url") > 0)
    AssertTrue "task/vision body carries the url", (InStr(mock.LastBody, "https://x/cat.png") > 0)
End Sub

Private Sub Test_Task_ImageGuards()
    ' Deterministic guards (no HTTP): empty prompt, and no key set.
    AssertTrue "task/image empty prompt", (Left$(IMAGE_GEN(""), 6) = "Error:")
    ' With no BFL key configured, IMAGE_GEN reports a helpful error (ProviderKeys
    ' has no "bfl" entry in the test config).
    AssertTrue "task/image no key", (InStr(IMAGE_GEN("a red square"), "image key") > 0)
End Sub

Private Sub Test_Task_Recall()
    ' Deterministic guard (no HTTP): missing embedding model -> error.
    Dim r As Variant
    r = RECALL("q", "some text", 3, "")
    AssertTrue "task/recall needs embed model", (Left$(CStr(r), 6) = "Error:")
End Sub

Private Sub Test_Task_Cosine()
    Dim a As New Collection, b As New Collection
    a.Add 1#: a.Add 2#: a.Add 3#
    b.Add 1#: b.Add 2#: b.Add 3#
    AssertEqual "task/cosine identical", "1", CStr(Round(Cosine(a, b), 4))

    Dim c As New Collection, d As New Collection
    c.Add 1#: c.Add 0#
    d.Add 0#: d.Add 1#
    AssertEqual "task/cosine orthogonal", "0", CStr(Round(Cosine(c, d), 4))
End Sub

Private Sub Test_Task_Embed()
    InstallMock "{""data"":[{""embedding"":[1.0,2.0,3.0]}]}"
    Dim v As Object
    Set v = EmbedVector("hello", "some-model", "openai")
    If v Is Nothing Then
        AssertEqual "task/embed parses vector", "3", "(nothing)"
    Else
        AssertEqual "task/embed vector length", "3", CStr(v.Count)
        AssertEqual "task/embed vector value", "2", CStr(v(2))
    End If
End Sub

Private Sub Test_Task_EmbedBatch()
    ' One /embeddings call returns a row per input; rows carry `index` and here
    ' arrive out of order, so the result must be re-aligned to input order.
    Dim mock As MockHttpClient
    Set mock = InstallMock("{""data"":[{""embedding"":[9.0],""index"":1},{""embedding"":[1.0],""index"":0}]}")

    Dim texts As New Collection
    texts.Add "a": texts.Add "b"
    Dim vecs As Object
    Set vecs = EmbedVectorsBatch(texts, "some-model", "openai")

    If vecs Is Nothing Then
        AssertEqual "task/embedBatch returns vectors", "2", "(nothing)"
    Else
        AssertEqual "task/embedBatch count", "2", CStr(vecs.Count)
        AssertEqual "task/embedBatch reorders by index (a)", "1", CStr(vecs(1)(1))
        AssertEqual "task/embedBatch reorders by index (b)", "9", CStr(vecs(2)(1))
    End If
    ' The whole batch was a single HTTP request.
    AssertEqual "task/embedBatch one HTTP call", "1", CStr(mock.CallCount)

    ' Ollama has no array-input endpoint -> returns Nothing (caller falls back).
    AssertTrue "task/embedBatch ollama falls back", (EmbedVectorsBatch(texts, "m", "ollama") Is Nothing)
End Sub

Private Sub Test_Agent_Tools()
    Dim tools As Collection
    Set tools = GetAgentTools()
    AssertEqual "agent/tools present", "True", CStr(tools.Count >= 5)
    AssertEqual "agent/write_range is a write tool", "True", CStr(IsWriteTool("write_range"))
    AssertEqual "agent/read_range is not a write tool", "False", CStr(IsWriteTool("read_range"))
    AssertEqual "agent/create_chart is a write tool", "True", CStr(IsWriteTool("create_chart"))

    ' create_chart must be registered in the tool list handed to the model.
    Dim i As Long, hasChart As Boolean
    For i = 1 To tools.Count
        If tools(i)("function")("name") = "create_chart" Then hasChart = True
    Next i
    AssertTrue "agent/create_chart registered", hasChart
End Sub

Private Sub Test_Agent_2DArray()
    Dim outer As New Collection, r1 As New Collection, r2 As New Collection
    r1.Add 1: r1.Add 2
    r2.Add 3: r2.Add 4
    outer.Add r1: outer.Add r2
    Dim a As Variant
    a = CollectionTo2DArray(outer)
    AssertEqual "agent/2darray dims", "2x2", CStr(UBound(a, 1)) & "x" & CStr(UBound(a, 2))
    AssertEqual "agent/2darray value", "4", CStr(a(2, 2))
End Sub

Private Sub Test_Agent_InvalidArrays()
    Dim a As Variant, emptyRows As New Collection
    a = CollectionTo2DArray(emptyRows)
    AssertTrue "agent/empty array is a no-op", IsEmpty(a)

    Dim flat As New Collection
    flat.Add 7: flat.Add 8
    a = CollectionTo2DArray(flat)
    AssertEqual "agent/flat array dims", "1x2", CStr(UBound(a, 1)) & "x" & CStr(UBound(a, 2))
    AssertEqual "agent/flat array value", "8", CStr(a(1, 2))

    Dim ragged As Object
    Set ragged = JsonConverter.ParseJson("[[1],[2,3]]")
    AssertAgentArrayRejected ragged, "agent/ragged array rejected"
    Dim mixed As Object
    Set mixed = JsonConverter.ParseJson("[1,[2]]")
    AssertAgentArrayRejected mixed, "agent/mixed array rejected"
    Dim nestedCell As Object
    Set nestedCell = JsonConverter.ParseJson("[[{}]]")
    AssertAgentArrayRejected nestedCell, "agent/object cell rejected"
End Sub

Private Sub AssertAgentArrayRejected(ByVal values As Object, ByVal testName As String)
    Dim a As Variant, errorNumber As Long
    On Error Resume Next
    a = CollectionTo2DArray(values)
    errorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    AssertEqual testName, "5", CStr(errorNumber)
End Sub

Private Sub Test_Agent_HexBool()
    AssertEqual "agent/hex color", CStr(RGB(255, 235, 156)), CStr(HexToColor("#FFEB9C"))
    AssertEqual "agent/bool from string", "True", CStr(ToBool("true"))
    AssertEqual "agent/bool from boolean", "True", CStr(ToBool(True))
    AssertEqual "agent/bool false", "False", CStr(ToBool("no"))
End Sub

Private Sub Test_Agent_ChatWithTools()
    InstallMock "{""choices"":[{""message"":{""role"":""assistant"",""content"":null,""tool_calls"":[{""id"":""c1"",""type"":""function"",""function"":{""name"":""write_range"",""arguments"":""{}""}}]}}]}"
    Dim msgs As New Collection
    msgs.Add MsgDict("system", "s")
    msgs.Add MsgDict("user", "u")
    Dim assistant As Object
    Set assistant = ChatWithTools(msgs, GetAgentTools(), "openai", "gpt-4o-mini")
    If assistant Is Nothing Then
        AssertEqual "agent/ChatWithTools parses tool_calls", "write_range", "(nothing)"
    Else
        AssertEqual "agent/ChatWithTools parses tool_calls", "write_range", CStr(assistant("tool_calls")(1)("function")("name"))
    End If
End Sub

' Exercise the full agent loop with real Excel cells, no provider or UI.
Private Sub Test_Agent_QueueWrites()
    Dim wb As Workbook, ws As Worksheet
    Dim mock As MockHttpClient, result As String
    Dim savedMcpUrl As String
    savedMcpUrl = modMcp.McpUrl
    On Error GoTo Failed
    modMcp.McpUrl = ""
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Activate
    ws.Range("A1").Value2 = 7
    ws.Range("B1").Value2 = 8
    ws.Range("A2").Value2 = 9
    ws.Range("B2").Value2 = 10

    Dim firstResponse As String, finalResponse As String
    firstResponse = "{""choices"":[{""message"":{""role"":""assistant"",""content"":null,""tool_calls"":[{""id"":""w1"",""type"":""function"",""function"":{""name"":""write_range"",""arguments"":{""address"":""A1"",""values"":[[1,2],[3,4]]}}},{""id"":""w2"",""type"":""function"",""function"":{""name"":""write_formula"",""arguments"":""{\""address\"":\""C1\"",\""formula\"":\""=SUM(A1:B2)\""}""}},{""id"":""r1"",""type"":""function"",""function"":{""name"":""read_range"",""arguments"":""{\""address\"":\""A1:B2\""}""}}]}}]}"
    finalResponse = "{""choices"":[{""message"":{""role"":""assistant"",""content"":""done""}}]}"

    Set mock = InstallMock("Error: unexpected extra request")
    mock.QueuePostResponse firstResponse
    mock.QueuePostResponse finalResponse
    result = RunAgentLoop("test queued edits", 3, "openai", "test-model", True)

    AssertEqual "agent/two model turns", "2", CStr(mock.CallCount)
    AssertTrue "agent/read before approval sees original independent rows", _
        (InStr(result, "A1:B2 = [[7,8],[9,10]]") > 0)
    AssertTrue "agent/queue write_range log", (InStr(result, "Queued write_range") > 0)
    AssertTrue "agent/queue write_formula log", (InStr(result, "Queued write_formula") > 0)
    AssertTrue "agent/write_range applied", (InStr(result, "applied write_range -> Wrote 2x2") > 0)
    AssertTrue "agent/write_formula applied", (InStr(result, "applied write_formula -> Set formula") > 0)
    AssertEqual "agent/first queued cell", "1", CStr(ws.Range("A1").Value2)
    AssertEqual "agent/second queued cell", "2", CStr(ws.Range("B1").Value2)
    AssertEqual "agent/third queued cell", "3", CStr(ws.Range("A2").Value2)
    AssertEqual "agent/fourth queued cell", "4", CStr(ws.Range("B2").Value2)
    AssertEqual "agent/queued formula", "=SUM(A1:B2)", CStr(ws.Range("C1").Formula)

    ' A failed second model turn must not commit an incomplete plan.
    ws.Range("A1:B2").Value2 = 99
    ws.Range("C1").ClearContents
    Set mock = InstallMock("Error: simulated timeout")
    mock.QueuePostResponse firstResponse
    result = RunAgentLoop("test failed plan", 3, "openai", "test-model", True)
    AssertEqual "agent/failure after two turns", "2", CStr(mock.CallCount)
    AssertTrue "agent/failed plan discarded", (InStr(result, "(queued changes discarded)") > 0)
    AssertEqual "agent/failed plan leaves first cell", "99", CStr(ws.Range("A1").Value2)
    AssertEqual "agent/failed plan leaves last cell", "99", CStr(ws.Range("B2").Value2)
    AssertTrue "agent/failed plan leaves formula empty", IsEmpty(ws.Range("C1").Value2)
    GoTo Cleanup

Failed:
    RecordResult "agent/queue integration runtime error", False, CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup

Cleanup:
    On Error GoTo 0
    modMcp.McpUrl = savedMcpUrl
    modHttp.ResetHttpClient
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

' Native Ollama uses message/tool_name, not choices/tool_call_id.
Private Sub Test_Agent_NativeOllama()
    Dim wb As Workbook, ws As Worksheet
    Dim mock As MockHttpClient, result As String
    Dim savedMcpUrl As String
    savedMcpUrl = modMcp.McpUrl
    On Error GoTo Failed
    modMcp.McpUrl = ""
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Activate

    Set mock = InstallMock("Error: unexpected extra request")
    mock.QueuePostResponse "{""message"":{""role"":""assistant"",""content"":"""",""thinking"":""plan"",""tool_calls"":[{""function"":{""index"":0,""name"":""write_range"",""arguments"":{""address"":""A1"",""values"":[[13]]}}},{""function"":{""index"":1,""name"":""write_formula"",""arguments"":{""address"":""B1"",""formula"":""=A1*2""}}}]},""done"":true}"
    mock.QueuePostResponse "{""message"":{""role"":""assistant"",""content"":""done""},""done"":true}"
    result = RunAgentLoop("native tool calls", 3, "ollama", "test-model", True)
    AssertEqual "agent/ollama turns", "2", CStr(mock.CallCount)
    AssertTrue "agent/ollama native endpoint", (InStr(mock.LastUrl, "/api/chat") > 0)
    AssertEqual "agent/ollama writes cell", "13", CStr(ws.Range("A1").Value2)
    AssertEqual "agent/ollama writes formula", "=A1*2", CStr(ws.Range("B1").Formula)
    AssertTrue "agent/ollama final text", (InStr(result, "done") > 0)

    Dim body As Object, msgs As Object
    Set body = JsonConverter.ParseJson(mock.LastBody)
    AssertTrue "agent/ollama disables streaming", Not CBool(body("stream"))
    AssertTrue "agent/ollama omits tool_choice", Not body.Exists("tool_choice")
    Set msgs = body("messages")
    AssertEqual "agent/ollama assistant message preserved", "plan", CStr(msgs(3)("thinking"))
    AssertEqual "agent/ollama first tool_name", "write_range", CStr(msgs(4)("tool_name"))
    AssertEqual "agent/ollama second tool_name", "write_formula", CStr(msgs(5)("tool_name"))
    AssertTrue "agent/ollama no tool_call_id", Not msgs(4).Exists("tool_call_id")
    GoTo Cleanup

Failed:
    RecordResult "agent/ollama runtime error", False, CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup

Cleanup:
    On Error GoTo 0
    modMcp.McpUrl = savedMcpUrl
    modHttp.ResetHttpClient
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

Private Sub Test_Agent_RejectMalformedCalls()
    Dim savedMcpUrl As String, mock As MockHttpClient, result As String
    savedMcpUrl = modMcp.McpUrl
    On Error GoTo Failed
    modMcp.McpUrl = ""
    Set mock = InstallMock("Error: unexpected extra request")
    mock.QueuePostResponse "{""choices"":[{""message"":{""role"":""assistant"",""content"":null,""tool_calls"":[{""id"":""bad"",""function"":{""name"":""write_range"",""arguments"":""not json""}},{""id"":""bad2"",""function"":{""name"":""write_range"",""arguments"":[]}},{""id"":""unknown"",""function"":{""name"":""unknown_tool"",""arguments"":{}}}]}}]}"
    mock.QueuePostResponse "{""choices"":[{""message"":{""role"":""assistant"",""content"":""recovered""}}]}"
    result = RunAgentLoop("reject malformed calls", 3, "openai", "test-model", True)
    AssertEqual "agent/invalid args still permit recovery", "2", CStr(mock.CallCount)
    AssertTrue "agent/invalid JSON rejected", (InStr(result, "Error: Tool arguments must be a JSON object.") > 0)
    AssertTrue "agent/unlisted tool rejected", (InStr(result, "Error: Unknown tool: unknown_tool") > 0)
    AssertTrue "agent/invalid writes not queued", (InStr(result, "Queued write_range") = 0)
    AssertTrue "agent/invalid writes not applied", (InStr(result, "applied write_range") = 0)

    Dim msgs As New Collection, assistant As Object
    msgs.Add MsgDict("user", "test")
    InstallMock "{}"
    Set assistant = ChatWithTools(msgs, GetAgentTools(), "openai", "test-model")
    AssertTrue "agent/missing assistant rejected", (assistant Is Nothing)
    InstallMock "{""message"":{""role"":""assistant"",""tool_calls"":{}}}"
    Set assistant = ChatWithTools(msgs, GetAgentTools(), "ollama", "test-model")
    AssertTrue "agent/invalid native tool_calls rejected", (assistant Is Nothing)
    GoTo Cleanup

Failed:
    RecordResult "agent/invalid calls runtime error", False, CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup

Cleanup:
    On Error GoTo 0
    modMcp.McpUrl = savedMcpUrl
    modHttp.ResetHttpClient
End Sub

Private Sub Test_Mcp_ParseRpc()
    Dim m As Object
    Set m = ParseRpcResult("{""jsonrpc"":""2.0"",""id"":5,""result"":{""x"":1}}", 5)
    AssertEqual "mcp/parse json result", "1", CStr(m("result")("x"))
    Set m = ParseRpcResult("event: message" & vbLf & "data: {""jsonrpc"":""2.0"",""id"":6,""result"":{""y"":2}}" & vbLf, 6)
    AssertEqual "mcp/parse SSE result", "2", CStr(m("result")("y"))
End Sub

Private Sub Test_Mcp_ListTools()
    Dim mock As MockHttpClient
    Set mock = InstallMock("Error: unexpected extra request")
    mock.QueuePostResponse "{""jsonrpc"":""2.0"",""id"":1,""result"":{""protocolVersion"":""2024-11-05""}}"
    mock.QueuePostResponse "{""jsonrpc"":""2.0"",""id"":2,""result"":{""tools"":[{""name"":""search"",""description"":""web search"",""inputSchema"":{""type"":""object"",""properties"":{""q"":{""type"":""string""}}}},{""name"":""fetch""},{""name"":""summarize""}]}}"
    Dim t As Collection
    Set t = McpListTools("https://mcp.example/rpc", "")
    If t Is Nothing Then
        AssertEqual "mcp/list tools", "search", "(nothing)"
    Else
        AssertEqual "mcp/list tools count", "3", CStr(t.Count)
        AssertEqual "mcp/list first tool name", "search", CStr(t(1)("function")("name"))
        AssertEqual "mcp/list second tool name", "fetch", CStr(t(2)("function")("name"))
        AssertEqual "mcp/list third tool name", "summarize", CStr(t(3)("function")("name"))
        AssertEqual "mcp/missing description", "", CStr(t(2)("function")("description"))
        AssertEqual "mcp/default schema type", "object", CStr(t(3)("function")("parameters")("type"))
    End If
End Sub

Private Sub Test_Mcp_AgentNameCollisions()
    Dim mock As MockHttpClient, wb As Workbook, result As String
    Dim savedMcpUrl As String
    savedMcpUrl = modMcp.McpUrl
    On Error GoTo Failed
    modMcp.McpUrl = "https://mcp.example/rpc"
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    wb.Worksheets(1).Name = "LocalOnly"
    Set mock = InstallMock("Error: unexpected extra request")
    mock.QueuePostResponse "{""jsonrpc"":""2.0"",""id"":1,""result"":{""protocolVersion"":""2024-11-05""}}"
    mock.QueuePostResponse "{""jsonrpc"":""2.0"",""id"":2,""result"":{""tools"":[{""name"":""list_sheets""},{""name"":""search""},{""name"":""search"",""description"":""duplicate""}]}}"
    mock.QueuePostResponse "{""choices"":[{""message"":{""role"":""assistant"",""content"":null,""tool_calls"":[{""id"":""r1"",""function"":{""name"":""list_sheets"",""arguments"":""{}""}}]}}]}"
    mock.QueuePostResponse "{""choices"":[{""message"":{""role"":""assistant"",""content"":""done""}}]}"
    result = RunAgentLoop("list local sheets", 3, "openai", "test-model", True)
    AssertEqual "mcp/collision does not make remote call", "4", CStr(mock.CallCount)
    AssertTrue "mcp/builtin list_sheets still runs locally", (InStr(result, "Sheets: LocalOnly") > 0)

    Dim body As Object, tools As Object, i As Long
    Dim builtins As Long, remotes As Long
    Set body = JsonConverter.ParseJson(mock.LastBody)
    Set tools = body("tools")
    For i = 1 To tools.Count
        Select Case CStr(tools(i)("function")("name"))
            Case "list_sheets": builtins = builtins + 1
            Case "search": remotes = remotes + 1
        End Select
    Next i
    AssertEqual "mcp/builtin schema appears once", "1", CStr(builtins)
    AssertEqual "mcp/remote schema appears once", "1", CStr(remotes)
    GoTo Cleanup

Failed:
    RecordResult "mcp/collision runtime error", False, CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup

Cleanup:
    On Error GoTo 0
    modMcp.McpUrl = savedMcpUrl
    modHttp.ResetHttpClient
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

Private Sub Test_Mcp_CallTool()
    InstallMock "{""jsonrpc"":""2.0"",""id"":3,""result"":{""content"":[{""type"":""text"",""text"":""result text""}]}}"
    AssertEqual "mcp/call tool text", "result text", McpCallTool("https://mcp.example/rpc", "search", New Dictionary, "")
End Sub

' ---- steering recipes -----------------------------------------------------------

' Write JSON with single quotes in tests; Jq turns them into double quotes.
Private Function Jq(ByVal src As String) As String
    Jq = Replace(src, "'", """")
End Function

Private Sub Test_Steering_A1()
    AssertTrue "steer/cell A1", IsA1Cell("A1")
    AssertTrue "steer/cell absolute", IsA1Cell("$XFD$1048576")
    AssertTrue "steer/cell row 0 rejected", Not IsA1Cell("A0")
    AssertTrue "steer/cell 4 letters rejected", Not IsA1Cell("ABCD1")
    AssertTrue "steer/cell range is not a cell", Not IsA1Cell("A1:B2")
    AssertTrue "steer/range A1:D1", IsA1Range("A1:D1")
    AssertTrue "steer/range single cell", IsA1Range("C2")
    AssertTrue "steer/range trailing colon rejected", Not IsA1Range("A1:")
    AssertTrue "steer/range sheet prefix rejected", Not IsA1Range("Sheet1!A1")
End Sub

Private Sub Test_Steering_Normalize()
    Dim task As Dictionary
    Set task = NormalizeSteeringTask(Jq("{'name':'01-format-header','ops':[" & _
        "{'op':'format','range':'A1:D1','bold':true,'font_size':12,'fill':'FFEB9C','align':'center'}," & _
        "{'op':'column_width','col':'B','width':18}," & _
        "{'op':'row_height','row':1,'height':24,'unit':'px'}," & _
        "{'op':'merge','range':'A1:B1'}," & _
        "{'op':'set_value','sheet':' Data ','ref':'A2','value':null}]}"))
    AssertEqual "steer/name", "01-format-header", task("name")
    AssertEqual "steer/recalc defaults false", "False", CStr(task("recalc"))
    AssertEqual "steer/op count", "5", CStr(task("ops").Count)
    AssertEqual "steer/format bold", "True", CStr(task("ops")(1)("bold"))
    AssertTrue "steer/format italic unset", IsEmpty(task("ops")(1)("italic"))
    AssertEqual "steer/column unit defaults chars", "chars", task("ops")(2)("unit")
    AssertEqual "steer/row unit px kept", "px", task("ops")(3)("unit")
    AssertEqual "steer/merge centres by default", "True", CStr(task("ops")(4)("center"))
    AssertEqual "steer/sheet trimmed", "Data", task("ops")(5)("sheet")
    AssertTrue "steer/null value kept", IsNull(task("ops")(5)("value"))
    AssertEqual "steer/summary", "01-format-header: 5 ops (1x format, 1x column_width, 1x row_height, 1x merge, 1x set_value)", _
        SummarizeSteeringTask(task)
End Sub

Private Sub Test_Steering_Rejects()
    AssertSteerRejects "{'ops':[]}", "non-empty", "empty ops"
    AssertSteerRejects "{'ops':[{'op':'explode'}]}", "unknown op", "unknown op"
    AssertSteerRejects "{'ops':[{'op':'set_value','ref':'A0','value':1}]}", "A1 cell", "bad cell"
    AssertSteerRejects "{'ops':[{'op':'set_value','ref':'A1','value':[1]}]}", "scalar value", "array value"
    AssertSteerRejects "{'ops':[{'op':'set_value','ref':'A1'}]}", "scalar value", "missing value"
    AssertSteerRejects "{'ops':[{'op':'format','range':'A1','align':'justify'}]}", "alignment", "bad align"
    AssertSteerRejects "{'ops':[{'op':'column_width','col':'B','width':0}]}", "positive", "zero width"
    AssertSteerRejects "{'ops':[{'op':'column_width','col':'B2','width':5}]}", "column letter", "bad column"
    AssertSteerRejects "{'ops':[{'op':'row_height','row':1.5,'height':5}]}", "1-based row", "fractional row"
    AssertSteerRejects "[1,2]", "must be an object", "array task"
End Sub

Private Sub AssertSteerRejects(ByVal json As String, ByVal fragment As String, ByVal label As String)
    Dim msg As String
    On Error Resume Next
    NormalizeSteeringTask Jq(json)
    msg = Err.Description
    On Error GoTo 0
    AssertTrue "steer/rejects " & label & " (" & msg & ")", (InStr(msg, "steering: ") = 1 And InStr(msg, fragment) > 0)
End Sub

Private Sub Test_Steering_Units()
    AssertEqual "steer/chars to points", "52.5", ScalarText(ColumnWidthToPoints(10))
    AssertEqual "steer/px to points", "15", ScalarText(ColumnWidthToPoints(20, "px"))
    AssertEqual "steer/points unchanged", "18", ScalarText(RowHeightToPoints(18))
    AssertEqual "steer/scalar decimal is locale-free", "3.5", ScalarText(3.5)
    AssertEqual "steer/scalar fraction", "0.25", ScalarText(0.25)
    AssertEqual "steer/scalar bool", "true", ScalarText(True)
End Sub

Private Sub Test_Steering_Run()
    Dim wb As Workbook, ws As Worksheet, result As String
    On Error GoTo Failed
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Activate

    ' 03-calc-sum in miniature: set_formula over C2:C3 must adjust per row.
    result = RunSteeringTask(Jq("{'name':'calc','recalc':true,'ops':[" & _
        "{'op':'set_value','ref':'A2','value':2},{'op':'set_value','ref':'B2','value':3.5}," & _
        "{'op':'set_value','ref':'A3','value':4},{'op':'set_value','ref':'B3','value':1.25}," & _
        "{'op':'set_formula','range':'C2:C3','formula':'A2*B2'}," & _
        "{'op':'set_formula','range':'D4','formula':'=SUM(C2:C3)'}," & _
        "{'op':'format','range':'A1:D1','bold':true,'number_format':'0.00','align':'right'}," & _
        "{'op':'merge','range':'E1:F2'}," & _
        "{'op':'column_width','col':'B','width':90,'unit':'points'}," & _
        "{'op':'row_height','row':1,'height':24}," & _
        "{'op':'assert','ref':'D4','equals':12}," & _
        "{'op':'assert','ref':'C3','equals':'5'}," & _
        "{'op':'assert','ref':'C2','equals':999}]}"))
    AssertTrue "steer/run summary (" & Left$(result, 60) & ")", (InStr(result, "calc: 13 ops applied") = 1)
    AssertEqual "steer/formula adjusted per row", "=A3*B3", CStr(ws.Range("C3").Formula)
    AssertEqual "steer/sum", "12", ScalarText(ws.Range("D4").Value2)
    AssertTrue "steer/assert ok", (InStr(result, "assert D4: expected ""12"", got ""12"" OK") > 0)
    AssertTrue "steer/assert mismatch reported", (InStr(result, "assert C2: expected ""999"", got ""7"" MISMATCH") > 0)
    AssertTrue "steer/bold", ws.Range("A1").Font.Bold
    AssertEqual "steer/align", CStr(xlRight), CStr(ws.Range("D1").HorizontalAlignment)
    AssertTrue "steer/merged", ws.Range("E1").MergeCells
    AssertTrue "steer/column width ~90pt", (Abs(ws.Columns("B").Width - 90) < 3)
    AssertEqual "steer/row height", "24", ScalarText(ws.Rows(1).RowHeight)

    ' Validation happens before any write.
    Dim msg As String
    ws.Range("H1").ClearContents
    On Error Resume Next
    RunSteeringTask Jq("{'ops':[{'op':'set_value','ref':'H1','value':1},{'op':'explode'}]}")
    msg = Err.Description
    On Error GoTo Failed
    AssertTrue "steer/invalid task rejected", (InStr(msg, "unknown op") > 0)
    AssertTrue "steer/invalid task wrote nothing", IsEmpty(ws.Range("H1").Value2)

    ' A failure while applying names the op and what already ran.
    On Error Resume Next
    RunSteeringTask Jq("{'ops':[{'op':'set_value','ref':'H2','value':1},{'op':'rename_sheet','from':'NoSuchSheet','to':'X'}]}")
    msg = Err.Description
    On Error GoTo Failed
    AssertTrue "steer/apply failure names op (" & msg & ")", (InStr(msg, "op 1 (rename_sheet) failed") > 0)
    AssertTrue "steer/apply failure lists applied ops", (InStr(msg, "already applied: set_value H2") > 0)
    GoTo Cleanup

Failed:
    RecordResult "steer/run runtime error", False, CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup

Cleanup:
    On Error GoTo 0
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

Private Sub Test_Agent_SteeringTools()
    Dim tools As Collection, toolNames As New Dictionary, i As Long, n As Variant
    Set tools = GetAgentTools()
    For i = 1 To tools.Count
        toolNames.Add CStr(tools(i)("function")("name")), True
    Next i
    For Each n In Array("set_number_format", "merge_cells", "unmerge_cells", "set_column_width", _
                        "set_row_height", "recalculate", "rename_worksheet", "run_steering")
        AssertTrue "agent/tool registered " & n, toolNames.Exists(CStr(n))
        AssertTrue "agent/tool needs approval " & n, IsWriteTool(CStr(n))
    Next n
    AssertEqual "agent/16 built-in tools (parity with Office.js)", "16", CStr(tools.Count)

    ' run_steering through the agent loop: queued, approved, applied.
    Dim wb As Workbook, ws As Worksheet, mock As MockHttpClient, result As String
    Dim savedMcpUrl As String
    savedMcpUrl = modMcp.McpUrl
    On Error GoTo Failed
    modMcp.McpUrl = ""
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Activate
    Set mock = InstallMock("Error: unexpected extra request")
    mock.QueuePostResponse Jq("{'choices':[{'message':{'role':'assistant','content':null,'tool_calls':[" & _
        "{'id':'s1','type':'function','function':{'name':'run_steering','arguments':{'task':{'name':'t','ops':[" & _
        "{'op':'set_value','ref':'A1','value':'Title'},{'op':'merge','range':'A1:C1'}]}}}}," & _
        "{'id':'s2','type':'function','function':{'name':'set_column_width','arguments':{'column':'B','width':'12'}}}]}}]}")
    mock.QueuePostResponse Jq("{'choices':[{'message':{'role':'assistant','content':'done'}}]}")
    result = RunAgentLoop("format the title", 3, "openai", "test-model", True)
    AssertTrue "agent/run_steering queued", (InStr(result, "Queued run_steering") > 0)
    AssertTrue "agent/run_steering applied (" & Left$(result, 200) & ")", (InStr(result, "applied run_steering -> t: 2 ops applied") > 0)
    AssertEqual "agent/run_steering wrote", "Title", CStr(ws.Range("A1").Value2)
    AssertTrue "agent/run_steering merged", ws.Range("A1").MergeCells
    AssertTrue "agent/quoted number accepted", (Abs(ws.Columns("B").ColumnWidth - 12) < 0.5)
    GoTo Cleanup

Failed:
    RecordResult "agent/steering tools runtime error", False, CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup

Cleanup:
    On Error GoTo 0
    modMcp.McpUrl = savedMcpUrl
    modHttp.ResetHttpClient
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

Private Function InstallMock(ByVal response As String) As MockHttpClient
    ' Fresh cache per test so cross-test prompts don't collide on cache keys.
    ClearLLMCache True
    Dim mock As MockHttpClient
    Set mock = New MockHttpClient
    mock.NextResponse = response
    modHttp.SetHttpClientForTest mock
    Set InstallMock = mock
End Function

Private Sub AssertEqual(ByVal testName As String, ByVal expected As String, ByVal actual As String)
    If StrComp(expected, actual, vbBinaryCompare) = 0 Then
        RecordResult testName, True, ""
    Else
        RecordResult testName, False, "expected=[" & expected & "] actual=[" & actual & "]"
    End If
End Sub

Private Sub AssertTrue(ByVal testName As String, ByVal condition As Boolean)
    RecordResult testName, condition, "condition was False"
End Sub

Private Sub RecordResult(ByVal testName As String, ByVal ok As Boolean, ByVal message As String)
    If ok Then
        mPass = mPass + 1
        mLog = mLog & "PASS  " & testName & vbCrLf
    Else
        mFail = mFail + 1
        mLog = mLog & "FAIL  " & testName & vbCrLf & "        " & message & vbCrLf
    End If

    mXml = mXml & "  <testcase name=""" & XmlEsc(testName) & """>"
    If Not ok Then mXml = mXml & "<failure message=""" & XmlEsc(message) & """></failure>"
    mXml = mXml & "</testcase>" & vbLf
End Sub

Private Sub WriteJUnit(ByVal summary As String)
    On Error Resume Next
    Dim path As String, xml As String
    path = ReportPath()
    xml = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbLf & _
          "<testsuite name=""ExcelLLM"" tests=""" & (mPass + mFail) & _
          """ failures=""" & mFail & """>" & vbLf & _
          mXml & "</testsuite>" & vbLf
    modText.WriteUtf8File path, xml
    Debug.Print "JUnit report: " & path & " (" & summary & ")"
End Sub

Private Function ReportPath() As String
    Dim d As String
#If Mac Then
    d = Environ$("TMPDIR")
    If d = "" Then d = "/tmp/"
    If Right$(d, 1) <> "/" Then d = d & "/"
#Else
    d = Environ$("TEMP")
    If d = "" Then d = Environ$("TMP")
    If Right$(d, 1) <> "\" Then d = d & "\"
#End If
    ReportPath = d & "excelllm_junit.xml"
End Function

Private Function XmlEsc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, Chr$(34), "&quot;")
    XmlEsc = s
End Function
