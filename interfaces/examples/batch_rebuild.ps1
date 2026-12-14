<#
.SYNOPSIS
    GoSHEETSEDIT safe batch rebuild example (PowerShell).
    Runs info -> audit -> batch (to a separate output folder) -> check without modifying source files.
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$ExePath,

    [Parameter(Mandatory = $true)]
    [string]$SourceDir,

    [Parameter(Mandatory = $true)]
    [string]$OutputDir,

    [ValidateSet("classic", "modern")]
    [string]$Mode = "classic",

    [string]$Extensions = ""
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $ExePath -PathType Leaf)) {
    throw "GoSHEETSEDIT.exe not found: $ExePath"
}

$ReportDir = Join-Path $env:TEMP ("gosheetsedit_reports_" + (Get-Date -Format "yyyyMMdd_HHmmss"))
New-Item -ItemType Directory -Path $ReportDir -Force | Out-Null

function Invoke-GoSHEETSEDIT {
    param([string[]]$CliArgs)
    $proc = Start-Process -FilePath $ExePath -ArgumentList $CliArgs -Wait -PassThru -NoNewWindow
    return $proc.ExitCode
}

Write-Host "[1/4] Checking GoSHEETSEDIT info..."
$infoReport = Join-Path $ReportDir "info.json"
$code = Invoke-GoSHEETSEDIT @("info", "--json", "--report", $infoReport)
if ($code -ne 0) { throw "info failed with exit code $code" }
Get-Content -Encoding UTF8 $infoReport

Write-Host "`n[2/4] Running read-only audit on $SourceDir ..."
$auditReport = Join-Path $ReportDir "audit.json"
$auditArgs = @("audit", $SourceDir, "--mode", $Mode, "--json", "--report", $auditReport)
if ($Extensions) { $auditArgs += @("--extensions", $Extensions) }
$code = Invoke-GoSHEETSEDIT $auditArgs
if ($code -ne 0) { throw "audit failed with exit code $code" }
$auditJson = Get-Content -Encoding UTF8 $auditReport -Raw | ConvertFrom-Json
Write-Host ("  Scanned: {0}, Needs attention: {1}, CSV recovered: {2}, Notices: {3}" -f `
    $auditJson.summary.total, $auditJson.summary.needsAttention, $auditJson.summary.csvRecovered, $auditJson.summary.totalNotices)

Write-Host "`n[3/4] Running safe batch rebuild to separate folder $OutputDir ..."
$batchReport = Join-Path $ReportDir "batch.json"
$batchArgs = @("batch", $SourceDir, "--output", $OutputDir, "--json", "--report", $batchReport)
if ($Extensions) { $batchArgs += @("--extensions", $Extensions) }
$code = Invoke-GoSHEETSEDIT $batchArgs
if ($code -ne 0) {
    if (Test-Path -LiteralPath $batchReport) { Get-Content -Encoding UTF8 $batchReport }
    throw "batch failed with exit code $code"
}
$batchJson = Get-Content -Encoding UTF8 $batchReport -Raw | ConvertFrom-Json
Write-Host ("  Written: {0}, Skipped: {1}, Errors: {2}" -f `
    $batchJson.summary.written, $batchJson.summary.skipped, $batchJson.summary.errors)

Write-Host "`n[4/4] Validating rebuilt output folder $OutputDir ..."
$checkReport = Join-Path $ReportDir "check.json"
$checkArgs = @("check", $OutputDir, "--mode", $Mode, "--json", "--report", $checkReport)
$code = Invoke-GoSHEETSEDIT $checkArgs
$checkJson = Get-Content -Encoding UTF8 $checkReport -Raw | ConvertFrom-Json
Write-Host ("  Check exit code: {0}, Total issues: {1}, Formula errors: {2}" -f `
    $code, $checkJson.summary.totalIssues, $checkJson.summary.formulaErrors)
Write-Host "Reports saved in: $ReportDir"
exit $code
