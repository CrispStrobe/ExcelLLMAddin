# XLAM build and verification

## Hosted CI (no Excel required)

```bash
python -m pip install --require-hashes --only-binary=:all: -r tools/requirements-xlam.txt
python -m unittest discover -s tools/tests -v
python tools/build_xlam.py
```

Python 3.10+ and [pyOpenVBA](https://github.com/WilliamSmithEdward/pyOpenVBA)
6.6.0 (MIT, no transitive dependencies) are sufficient. The wheel hash is pinned.
The build uses the existing Excel-authored workbook as a template; it does not
execute macros or need API keys, Microsoft Office, COM, a Windows license, or
a self-hosted runner. Its output is a **source-only XLAM candidate**, not a
claim that VBA has compiled or run in real Excel.

GitHub Actions runs this job on pull requests, main pushes and manual dispatch.
On success download the artifact named `ExcelLLMAddin-xlam-source-<commit>`
from the Actions run. It contains:

- `ExcelLLMAddin.xlam` (unsigned source-only add-in).
- `ExcelLLMAddin.build.json` (SHA-256, source-file digests, module inventory and
  template provenance).

The macOS installer workflow also builds the same source-only payload instead
of packaging the stale root binary. The local installer uses `dist/` unless
`XLAM` is set explicitly.

## Template contract

The root `ExcelLLMAddin.xlam` is a locked, Excel-authored template, not the
current distributable. Its designer storage preserves the 28-control
`frmLLMPane` form, project references and workbook package. The template and
`.frm/.frx` were last authored together at commit
`82d13265a505ab10f51f58a920d180fb4e8e6c63`.

The builder checks their exact Git blob hashes in `tools/xlam-template.json`,
discovers root and vendor modules, updates existing modules, adds missing
standard/classes, rejects untracked executable modules, and verifies all source
after saving and reopening. The source check retains member-level attributes
(including Dictionary default-member metadata); it normalizes EOLs and the
generated class base attribute. It checks ZIP CRCs, unchanged non-VBA parts,
pyOpenVBA integrity and zero VBA text offsets (no old compiled module prefix).

Empty workbook/sheet/chart modules are recognised by their host class
(`VB_Base`), not by name, because the template was authored in a German Excel
(`DieseArbeitsmappe`, `Tabelle1`…). The template still holds `modConfig` and
`modMenu` as `Modul1`/`Modul2`: those two sources lacked `Attribute VB_Name`
when it was authored. `renamed_modules` in the lock maps each stale template
name to its source module; the builder renames exactly those and fails if a
listed module is missing. Drop the map at the next native template refresh.

Form changes (including its code-behind), new forms, removal/other renames of old
modules, changed template binary, or project reference changes require a
deliberate native template refresh. Most logic resides in `modPane.bas`, so
normal task-pane logic fixes can use hosted CI without editing the form.

Refresh procedure on Windows with Desktop Excel:

1. Build/import all current modules and form; run tests; check the pane and
   ensure the entire project compiles in the VBA editor.
2. Save the verified workbook as root `ExcelLLMAddin.xlam`. If form layout
   changed export the matching `.frm/.frx` pair.
3. Review the diff. Update the three Git blob hashes in
   `tools/xlam-template.json` (`git hash-object --no-filters <file>`). Record
   the source commit used to build the refreshed template. Do not edit the
   lock merely to bypass a failed verification.
4. Commit the template/form/lock together and run hosted packaging again.

Use a checkout preserving the locked file bytes (e.g. LF on the hosted Linux
runner); automatic line-ending conversion of the locked form will fail closed.

## Native validation and release gate

On a licensed Windows workstation with Desktop Excel, a dedicated interactive
build/test account and trusted local source:

```powershell
pwsh tools/Run-Tests.ps1
pwsh tools/Build-Addin.ps1 -Output dist/ExcelLLMAddin.xlam
```

Enable **Trust access to the VBA project object model** explicitly for this
account in Excel's Trust Center. The scripts do not set global macro security
to "enable all". Run the native regression suite on Desktop Excel and smoke-test
the exact hosted candidate (open, no repair prompt, compile in VBE, RunAllTests,
task pane, agent + Ollama). Record its artifact SHA-256, OS and Excel version
before distributing. A native build is a useful independent comparison, not
proof that the hosted candidate has executed.

The optional native CI job is deliberately disabled in the public repository.
For automation, use a private build mirror, restricted to trusted main commits
and a dedicated isolated Windows machine with licensed Excel, labeled
`self-hosted, windows, excel`. Configure `HAS_WINDOWS_EXCEL_RUNNER=true` there.
Do not connect a persistent self-hosted runner to a public repo: untrusted
workflow code can compromise the machine, even if a particular job is guarded.
Office COM is not supported by Microsoft as ordinary unattended server-side
automation; use an interactive session, account/licensing appropriate for the
use, and job timeouts. Neither a signed installer nor an artifact hash replaces
the real-Excel smoke test.

References:

- [pyOpenVBA 6.6.0](https://pypi.org/project/pyOpenVBA/6.6.0/)
- [GitHub runner images](https://github.com/actions/runner-images)
- [GitHub secure use of self-hosted runners](https://docs.github.com/en/actions/reference/security/secure-use)
- [Microsoft considerations for unattended Office automation](https://learn.microsoft.com/en-us/office/client-developer/integration/considerations-unattended-automation-office-microsoft-365-for-unattended-rpa)
