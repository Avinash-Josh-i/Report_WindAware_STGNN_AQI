# Build the report PDFs with a LaTeX distribution providing pdflatex and bibtex.
param(
    [ValidateSet("report", "synopsis", "all")]
    [string]$Target = "report"
)

$ErrorActionPreference = "Stop"
Push-Location $PSScriptRoot
try {
    function Invoke-ReportCommand {
        param([string]$Executable, [string[]]$Arguments)
        & $Executable @Arguments | Out-Null
        if ($LASTEXITCODE -ne 0) {
            throw "$Executable failed with exit code $LASTEXITCODE."
        }
    }

    function Build-ReportDocument {
        param([string]$Name, [bool]$UseBibliography)
        Write-Host "Building $Name.tex"
        $latexArguments = @("-interaction=nonstopmode", "-halt-on-error", "$Name.tex")
        Invoke-ReportCommand "pdflatex" $latexArguments
        if ($UseBibliography) { Invoke-ReportCommand "bibtex" @($Name) }
        Invoke-ReportCommand "pdflatex" $latexArguments
        Invoke-ReportCommand "pdflatex" $latexArguments
        $problems = Select-String -Path "$Name.log" -Pattern '^!|undefined (references|citations)|Citation .* undefined|Reference .* undefined'
        if ($problems) {
            $problems | ForEach-Object { Write-Warning $_.Line }
            throw "Unresolved errors in $Name.log."
        }
        Write-Host "Built $Name.pdf" -ForegroundColor Green
    }

    if ($Target -in @("report", "all")) {
        Build-ReportDocument "WindAware_STGNN_for_AQI_Prediction" $true
    }
    if ($Target -in @("synopsis", "all")) {
        Build-ReportDocument "PartA_Synopsis_Report" $false
    }
} finally {
    Pop-Location
}
