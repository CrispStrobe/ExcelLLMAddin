<#
.SYNOPSIS
  Build ExcelLLMAddin.xlam from the text source modules (source of truth).

.DESCRIPTION
  Creates a fresh workbook, imports every VBA module from source, and saves it as
  a .xlam add-in. This makes the binary a build artifact rather than a
  hand-edited file that drifts from the .bas/.cls sources. Requires Desktop Excel
  with "Trust access to the VBA project object model" enabled for a dedicated
  build account. For source-only packaging without Excel, see build_xlam.py.
#>
[CmdletBinding()]
param(
    [string]$RepoRoot = (Resolve-Path "$PSScriptRoot\.."),
    [string]$Output   = "$PSScriptRoot\..\ExcelLLMAddin.xlam"
)

$ErrorActionPreference = "Stop"

# Import order: vendored parser + its Dictionary first, then first-party.
$modules = @(
    "vendor\Dictionary.cls",
    "vendor\JsonConverter.bas",
    "modText.bas",
    "IHttpClient.cls",
    "MockHttpClient.cls",
    "WinHttpClient.cls",
    "CurlClient.cls",
    "modHttp.bas",
    "modConfig.bas",
    "modLLMFunctions.bas",
    "modTasks.bas",
    "modAgent.bas",
    "modMcp.bas",
    "modSteering.bas",
    "modMenu.bas",
    "modPane.bas",
    "frmLLMPane.frm",
    "modTests.bas"
)

$xlOpenXMLAddIn = 55
$outFull = [System.IO.Path]::GetFullPath($Output)
if ([System.IO.Path]::GetExtension($outFull) -ne ".xlam") { throw "Output must end in .xlam" }
$outDir = Split-Path -Parent $outFull
New-Item -ItemType Directory -Path $outDir -Force | Out-Null
$stage = Join-Path $outDir (".build-" + [Guid]::NewGuid().ToString("N") + ".xlam")

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
# ForceDisable so an already-installed ExcelLLMAddin.xlam isn't auto-loaded into
# this build instance (it would lock the output file and fail SaveAs).
$excel.AutomationSecurity = 3
try {
    $wb = $excel.Workbooks.Add()
    foreach ($m in $modules) {
        $path = Join-Path $RepoRoot $m
        if (-not (Test-Path $path)) { throw "Missing module: $path" }
        Write-Host "Importing $m"
        [void]$wb.VBProject.VBComponents.Import($path)
    }

    # Do not destroy the previous good binary if Excel fails to save.
    $wb.SaveAs($stage, $xlOpenXMLAddIn)
    $wb.Close($false)
    if (-not (Test-Path -LiteralPath $stage)) { throw "Excel produced no XLAM" }
    Move-Item -LiteralPath $stage -Destination $outFull -Force
    Write-Host "Built add-in -> $outFull"
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Force }
}
