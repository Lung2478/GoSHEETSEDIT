# MIT License — Copyright (c) 2026 GoXEDIT Project (Lung2478)
# Example: Batch-convert legacy Big5 CSVs and external workbooks to clean .xlsx
param(
    [Parameter(Mandatory=$true)][string]$InputDir,
    [Parameter(Mandatory=$true)][string]$OutputDir,
    [string]$ExePath = ".\GoSHEETSEDIT.exe"
)

Write-Host "Running dry-run preview first..."
& $ExePath batch $InputDir --output $OutputDir --recursive --dry-run --json

Write-Host "Executing non-destructive batch conversion..."
& $ExePath batch $InputDir --output $OutputDir --recursive --json --report "$OutputDir\batch_report.json"
