# PLAN: native Windows + Excel validation (written 2026-12-08)

You are on a **Windows machine with licensed Desktop Excel**. Everything below
was written and statically checked on macOS/Linux without Excel: no VBA in this
repo has been compiled or run since PR #5. Your job is to compile it, run the
VBA test suite, fix what breaks, refresh the locked XLAM template, and push.
This file is the full brief; `docs/XLAM_BUILD.md` has background.

## 0. Ground rules

- Work on a branch (`fix/native-validation-20261208` or similar). Push at every
  checkpoint (a green test run, a fix, the template refresh). If everything is
  green, merge to `main` yourself; otherwise open a PR describing what is left.
- Hosted CI is slow (starved queue). Reproduce its jobs locally instead
  (section 6) rather than waiting for it.
- **Fix the source, never the test or the lock to make it pass.** The text files
  (`*.bas`, `*.cls`, `frmLLMPane.frm/.frx`) are the source of truth; the root
  `ExcelLLMAddin.xlam` is a locked template, not a build artifact.
- Do not lower Office macro security globally. Enable **Trust access to the VBA
  project object model** for this account only (Excel → Options → Trust Center
  → Trust Center Settings → Macro Settings).
- No issues or PRs in other people's repos.

## 1. Setup

```powershell
git clone https://github.com/CrispStrobe/ExcelLLMAddin.git   # or: git pull on main
cd ExcelLLMAddin
git config core.autocrlf false   # the template lock checks exact file bytes
git checkout -b fix/native-validation-20261208
```

Note your Excel version and language (File → Account → About Excel). The
current template was saved from a **German** Excel (host modules are named
`DieseArbeitsmappe`, `Tabelle1-3`). The builder copes with either language.

## 2. What is unvalidated (review these first)

| Change | Files | Covered by (in `modTests.bas`) |
|---|---|---|
| `Attribute VB_Name` added; were imported as `Module1/2` (`Modul1/2` in German) | `modConfig.bas`, `modMenu.bas` | every test (they would not resolve otherwise) |
| Provider URLs generated: `DefaultBaseURL()` between `' <providers:generated>` markers; `InitializeDefaults`, `GetBaseURL`, the menu dialogs call it | `modConfig.bas`, `modMenu.bas` | `Test_Config_DefaultBaseURL` |
| New module: steering recipe validator + executor (port of `officejs/src/core/steering.ts`) | `modSteering.bas` (new) | `Test_Steering_A1`, `_Normalize`, `_Rejects`, `_Units`, `_Run` |
| 8 new agent tools: `set_number_format`, `merge_cells`, `unmerge_cells`, `set_column_width`, `set_row_height`, `recalculate`, `rename_worksheet`, `run_steering` (all approve-before-apply) | `modAgent.bas` | `Test_Agent_SteeringTools`, `Test_Agent_Tools` |
| `modSteering.bas` added to the import lists | `tools/Build-Addin.ps1`, `tools/Run-Tests.ps1` | the build itself |

Spots most likely to need a fix at compile or run time:

- `modSteering.bas` uses `Like` for A1 parsing (no `VBScript.RegExp`, for Mac),
  late-bound default-member chains such as `task("ops")(i)("op")`, and
  `Application.ActiveSheet` typed as `Worksheet` (a chart sheet would fail).
- `SetColumnWidthPoints` converts points to Excel's character width by scaling
  twice. The test allows ±3 pt; if it misses, fix the method, not the tolerance.
- `MergeRange` sets `Application.DisplayAlerts = False` and restores it
  afterwards, so a merge never stops on Excel's "keep only upper-left value"
  prompt. Make sure the restore also happens when the merge fails.
- `ScalarText` formats numbers with `Str$` so asserts compare `"3.5"` the same
  way in a German locale. Check that `assert` behaves the same on your locale.
- Office.js parity: `write_formula` / `set_formula` over a multi-cell range must
  **adjust relative references per cell** (`C2:C3` with `=A2*B2` gives
  `=A3*B3` in C3). VBA's `Range.Formula` does this natively. Office.js was fixed
  the same day to match.

## 3. Compile and run the suite

1. `pwsh tools/Run-Tests.ps1` imports every module into a fresh workbook, runs
   `RunAllTests` headless and writes `test-results.xml` (JUnit). It exits
   non-zero on any failure; expect exit code 0 and no `<failure>` in the report.
2. If an import or compile fails, open the workbook it leaves behind (or import
   by hand). In the VBE use **Debug → Compile VBAProject** until it is clean.
   Fix each error in the `.bas`/`.cls` text, not only in the VBE: the VBE edits
   are lost on the next import.
3. Re-run until green. Commit the fixes and push.

Watch out when copying code back out of the VBE: it re-cases identifiers
project-wide (a local `Dim width` turns every `.Width` into `.width`). Keep
diffs to real changes. New locals avoid names of Excel properties for this
reason.

## 4. Build and smoke-test the native add-in

```powershell
pwsh tools/Build-Addin.ps1 -Output dist/ExcelLLMAddin.xlam
```

Load `dist/ExcelLLMAddin.xlam` (File → Options → Add-ins → Excel Add-ins →
Browse) and walk through `docs/MANUAL_TEST_CHECKLIST.md`. At minimum:

- It opens with no repair prompt. In the VBE, **Compile VBAProject** is clean.
- Task pane (`frmLLMPane`) opens. Settings menu: Ollama and one cloud provider
  dialog each show the right default URL (now from `DefaultBaseURL`).
- `=PROMPT("say hi")` works against a real provider or local Ollama.
- Agent with Ollama (`RunAgent`): ask it to "make A1:D1 a bold, centred title
  row and widen column B". Expect the new tools to be queued, approval prompt,
  correct result.
- Steering: in the agent, paste the content of `steering/03-calc-sum.json` and
  ask it to run that recipe. Expect one `run_steering` approval, C3 = `=A3*B3`
  (= 5), D4 = 12. Then do `steering/05-merge-geometry.json`.

Record OS, Excel version and language, the `dist/ExcelLLMAddin.xlam` SHA-256 and
the result in the PR/commit message.

## 5. Refresh the locked template

Do this only after sections 3 and 4 are green. It removes the
`Modul1/Modul2` workaround.

1. Use the verified native build as the new template:
   `Copy-Item dist/ExcelLLMAddin.xlam ExcelLLMAddin.xlam`.
   If the form layout changed (it should not have), also export
   `frmLLMPane.frm/.frx` from the VBE.
2. Update `tools/xlam-template.json`:
   - `git_blobs`: `git hash-object --no-filters <file>` for
     `ExcelLLMAddin.xlam`, `frmLLMPane.frm` and `frmLLMPane.frx`;
   - `template_commit`: the commit you built from;
   - **delete the `renamed_modules` block**: the new template has `modConfig` and
     `modMenu` under their real names. The builder fails if a listed module is
     missing, so leaving the block in is an error.
3. Remove the `Modul1`/`Modul2` paragraph from the "Template contract" section
   of `docs/XLAM_BUILD.md`.
4. Run the source-only builder against the new template (section 6) and commit
   template, form, lock and docs together.

## 6. Reproduce CI locally (hosted queue is slow)

```powershell
# XLAM source-only package job
python -m venv $env:TEMP\xlam-venv
& $env:TEMP\xlam-venv\Scripts\python -m pip install --require-hashes --only-binary=:all: -r tools/requirements-xlam.txt
& $env:TEMP\xlam-venv\Scripts\python -m unittest discover -s tools/tests -v
& $env:TEMP\xlam-venv\Scripts\python tools/build_xlam.py   # -> dist/ExcelLLMAddin.xlam

# Office.js job (only if you touched officejs/ or modConfig.bas)
cd officejs; npm ci; npm run typecheck; npm test; npm run build; cd ..
```

The "Source sanity checks" job is a bash script in `.github/workflows/ci.yml`
(`Option Explicit` everywhere, class headers, `Attribute VB_Name` equal to the
file name). Run it from Git Bash if you add or rename a module.

`modConfig.bas` holds a generated block. If you change provider URLs, edit
`shared/providers.json` and run `npm run gen:providers` in `officejs/`; never
edit the block by hand (a Jest test fails if it is stale).

## 7. Done when

- `Run-Tests.ps1` exits 0. Quote the assertion count in the commit message;
  do not commit `test-results.xml` (it is an artifact).
- Native build smoke-tested as in section 4, details recorded.
- Template refreshed, `renamed_modules` gone, the source-only build green
  against it.
- Everything pushed and merged to `main` (or a PR listing what is left).
- Update `HANDOFF.md`: its "NOT verified here" section should say what you
  verified, with dates. Delete this `PLAN.md` in the same commit, or mark it
  done at the top.
