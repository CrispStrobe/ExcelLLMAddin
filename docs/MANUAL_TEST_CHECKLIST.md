# Build & validate the VBA `.xlam` (Mac)

The source-only XLAM can now be packaged on Linux/macOS or hosted CI via
`python tools/build_xlam.py` (see [XLAM_BUILD.md](XLAM_BUILD.md)). The tests
below still require Desktop Excel. Excel for Mac lacks Windows COM/VBProject
automation, so the manual import path is useful for refreshing the template
or diagnosing a runtime issue. For Windows use `tools/Run-Tests.ps1`.

## 0. Import the modules (VBA editor)

Open Excel, then **Tools ▸ Macro ▸ Visual Basic Editor** (or ⌥F11). Select your
workbook's project, **File ▸ Import File…**, and import all of these (order doesn't
matter):

- `vendor/Dictionary.cls`, `vendor/JsonConverter.bas`
- `modText.bas`, `IHttpClient.cls`, `MockHttpClient.cls`, `WinHttpClient.cls`, `CurlClient.cls`, `modHttp.bas`
- `modConfig.bas`, `modLLMFunctions.bas`
- `modTasks.bas`, `modAgent.bas`, `modMcp.bas`
- `modMenu.bas`, `modTests.bas`

## 1. Run the self-tests (no network)

- [ ] In the Immediate window (⌘G), run: `?RunAllTests(True)`
- [ ] Dialog reports **`FAIL: 0`** (UTF-8, JSON, request/parse, cache,
      task helpers, embeddings, agent, MCP). The agent tests use a disposable
      workbook and scripted mock responses to verify queued edits, multi-row
      reads, invalid arrays and discarding a plan after a model error. If anything fails, read the Immediate
      window log and send it over.

Then **File ▸ Save As ▸ Excel Add-in (.xlam)** as `ExcelLLMAddin.xlam`. Enable it
via **Tools ▸ Excel Add-ins**. (Or `installer/mac-xlam/` builds a `.pkg`.)

## 2. Core, in cells (needs a provider — Ollama offline, or a cloud key)

Configure first: **Tools ▸ Macro ▸ ShowSettings** (pick provider/model/key).

- [ ] `=LLM_CONFIG()` shows the provider/model
- [ ] `=LIST_MODELS("ollama")` spills your models
- [ ] `=PROMPT("Say hello")` returns text (not `Error:`)

## 3. Task functions

- [ ] `=CLASSIFY("I love this", "Positive,Negative")` → `Positive`
- [ ] `=TRANSLATE("good morning", "German")` → `Guten Morgen`
- [ ] `=SENTIMENT("this is terrible")` → `Negative`
- [ ] `=SUMMARIZE(A1, 10)` (A1 = a paragraph) → short summary
- [ ] `=EXTRACT("call bob@x.com", "the email")` → `bob@x.com`
- [ ] `=LIST("3 primary colors", 3)` → spills 3 rows
- [ ] `=FIELDS("Bob, 30, NYC", "name,age,city")` → spills a row of 3
- [ ] `=MAP(A1:A5, "translate to French")` → spills results per cell
- [ ] `=ASK("how many?", A1:B5)` → answer using the range as context
- [ ] `=SIMILARITY("cat","kitten","<embedding-model>")` → a number near 1
      (needs an embeddings-capable provider, e.g. Nebius `Qwen/Qwen3-Embedding-8B`)

## 4. Agent (the offline AI editor)

- [ ] **Tools ▸ Macro ▸ RunAgent**, enter: *"In D1 put the sum of B2:B10, then bold
      anything over 100"* (with numbers in B2:B10)
- [ ] It shows an action log, then a Yes/No **"Apply N changes?"** prompt
- [ ] Click **Yes** → D1 gets `=SUM(B2:B10)` and the formatting is applied
- [ ] Repeat in a disposable sheet and click **No** → no queued edits are applied
- [ ] Confirm the headless `RunAllTests(False)` agent regression applies two
      queued writes without showing a dialog; a failed next model turn must
      leave the workbook unchanged. These tests require Desktop Excel.
- [ ] Open the exact CI-generated XLAM with macros allowed for this trusted file;
      ensure no repair prompt, open the task pane, and run the offline tests.
      Record its SHA-256 and Excel version.
- [ ] (Optional) `SetMcpServer` with an MCP URL, then RunAgent again — the server's
      tools appear alongside the Excel tools

## 5. Transport correctness (the historic bug classes)

- [ ] Umlauts: `=PROMPT("Antworte nur mit: Grüße")` → `Grüße` (no `√º` mojibake)
- [ ] Injection-safe: `=PROMPT("Echo verbatim: '; ls / #  \"quotes\" $HOME")` →
      returned as data, no shell interpretation
- [ ] Concurrency: fill `A1:A10` with `=PROMPT("Return "&ROW())` → each cell its own
      number (no cross-talk)

## 6. Fully offline (Ollama)

- [ ] Disconnect from the network, `ollama serve` running with a pulled model
- [ ] Configure provider **ollama**, then `=PROMPT(...)`, a task function, and
      **RunAgent** all work with no internet. Use a tool-capable Ollama model.
- [ ] With each edition (VBA and Office.js), ask the agent to read a range,
      write two different cells and summarize. Verify the non-streaming native
      `/api/chat` requests include tool schemas and the next request contains
      the assistant tool calls and named tool results.
- [ ] Confirm malformed tool arguments do not execute or queue worksheet
      edits. MCP tools with names reserved by Excel must not shadow the built-ins.
- [ ] Run the Office.js regressions with `cd officejs && npm ci && npm test`;
      run `RunAllTests(False)` for the native VBA fixtures in Desktop Excel.

The native tool-calling protocol is documented at
https://docs.ollama.com/capabilities/tool-calling. The deterministic mock tests
cover its request/response format; live Ollama and Desktop Excel still need
smoke testing.

## Record the run

Note OS + Excel version and any failures in the PR/commit so we track which
builds are verified. PR #4 and the follow-up agent fixes change the VBA source;
rebuild `ExcelLLMAddin.xlam` from the updated modules before distributing it.
Do not treat the previously committed binary as containing these fixes.

Windows equivalent (from the repository root, with Desktop Excel installed):

```powershell
pwsh tools/Run-Tests.ps1
pwsh tools/Build-Addin.ps1
```

GitHub-hosted CI runs the Office.js suite, source checks and source-only XLAM
packaging. Native VBA tests run on a licensed Excel workstation or an isolated
private Windows runner; do not enable a persistent runner on the public repo.
