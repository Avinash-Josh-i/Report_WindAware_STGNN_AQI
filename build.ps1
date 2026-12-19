# Build the report PDFs with MiKTeX (no Perl/latexmk needed).
# Usage (from this folder, in PowerShell):
#   .\build.ps1            -> builds the main report
#   .\build.ps1 synopsis   -> builds the Part A synopsis
#   .\build.ps1 all        -> builds both
param([string]$Target = "report")

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

function Invoke-Build([string]$Name, [bool]$UseBib) {
    Write-Host "== Building $Name.tex =="
    pdflatex -interaction=nonstopmode "$Name.tex" | Out-Null
    if ($UseBib) { bibtex $Name | Out-Null }
    pdflatex -interaction=nonstopmode "$Name.tex" | Out-Null
    pdflatex -interaction=nonstopmode "$Name.tex" | Out-Null

    $problems = Select-String -Path "$Name.log" -Pattern '^! |undefined'
    if ($problems) {
        Write-Host "Problems found (see $Name.log):" -ForegroundColor Yellow
        $problems | Select-Object -First 15 | ForEach-Object { Write-Host "  $($_.Line)" }
    } else {
        Write-Host "OK -> $Name.pdf" -ForegroundColor Green
    }
}

if ($Target -in @("report", "all"))   { Invoke-Build "WindAware_STGNN_for_AQI_Prediction" $true }
if ($Target -in @("synopsis", "all")) { Invoke-Build "PartA_Synopsis_Report" $false }
