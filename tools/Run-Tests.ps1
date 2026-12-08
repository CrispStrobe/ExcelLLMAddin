<#
.SYNOPSIS
  Headless test runner for the ExcelLLM add-in (Windows CI).

.DESCRIPTION
  Opens Excel via COM, imports every VBA source module (first-party + vendored),
  invokes the in-workbook RunAllTests harness with no UI, copies out the JUnit
  report, and exits non-zero if any test failed. Requires Desktop Excel.

  Because the harness injects MockHttpClient, no network or provider is needed.

.NOTES
  Requires "Trust access to the VBA project object model" for a dedicated
  test account. The script does not change Office macro security settings.
#>
[CmdletBinding()]
param(
    [string]$RepoRoot = (Resolve-Path "$PSScriptRoot\.."),
    [string]$OutputXml = "$PSScriptRoot\..\test-results.xml"
)

$ErrorActionPreference = "Stop"

# Remove stale reports so an aborted test run can never reuse a green result.
$report = Join-Path $env:TEMP "excelllm_junit.xml"
$OutputXml = [System.IO.Path]::GetFullPath($OutputXml)
New-Item -ItemType Directory -Path (Split-Path -Parent $OutputXml) -Force | Out-Null
foreach ($p in @($report, $OutputXml)) {
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force }
}

# Source modules to import, in dependency-friendly order. Vendored parser first.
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

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable (no auto macros)

$failCount = 1
try {
    $wb = $excel.Workbooks.Add()

    foreach ($m in $modules) {
        $path = Join-Path $RepoRoot $m
        if (-not (Test-Path $path)) { throw "Missing module: $path" }
        Write-Host "Importing $m"
        [void]$wb.VBProject.VBComponents.Import($path)
    }

    Write-Host "Running RunAllTests..."
    # RunAllTests(showUI:=False) returns the failure count.
    $failCount = [int]$excel.Run("RunAllTests", $false)

    # The result count alone is not enough: require a fresh, complete JUnit report.
    if (-not (Test-Path -LiteralPath $report)) {
        throw "No fresh JUnit report produced at $report"
    }
    if ($report -ne $OutputXml) { Copy-Item -LiteralPath $report -Destination $OutputXml -Force }
    [xml]$junit = Get-Content -LiteralPath $OutputXml -Raw -Encoding utf8
    $cases = $junit.SelectNodes("/testsuite/testcase")
    $failures = $junit.SelectNodes("/testsuite/testcase/failure")
    if ($cases.Count -lt 1 -or $cases.Count -ne [int]$junit.testsuite.tests -or
        $failures.Count -ne $failCount -or $failures.Count -ne [int]$junit.testsuite.failures) {
        throw "Missing or inconsistent test results (VBA return value and JUnit disagree)"
    }
    Write-Host "JUnit report -> $OutputXml ($($cases.Count) assertions)"

    $wb.Close($false)
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

if ($failCount -ne 0) {
    Write-Error "$failCount test(s) failed."
    exit 1
}
Write-Host "All tests passed."
exit 0
