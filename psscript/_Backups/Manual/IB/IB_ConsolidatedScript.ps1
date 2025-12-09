<# IB_ConsolidatedScript.ps1 — robust runner for IB_POS.ps1 and IB_TRAN.ps1 #>
param(
    [Parameter(Mandatory = $true)]
    [string]$filePath
    # If your child scripts accept -sheetName, you can uncomment and set these:
    # ,[string]$posSheet = "Position trade date basis"
    # ,[string]$trnSheet = "Transaction trade date basis"
)

$ErrorActionPreference = 'Stop'

if (-not (Test-Path -LiteralPath $filePath)) {
    Write-Host "ERROR: Excel file not found: $filePath"
    exit 1
}

Write-Host "Starting IB ingestion workflow..."
Write-Host "Workbook: $filePath"

# Script paths
$ibPosScript = "C:\TradeBlotter\psscript\IB\IB_POS.ps1"
$ibTrnScript = "C:\TradeBlotter\psscript\IB\IB_TRAN.ps1"

foreach ($p in @($ibPosScript, $ibTrnScript)) {
    if (-not (Test-Path -LiteralPath $p)) {
        Write-Host "ERROR: Script not found: $p"
        exit 1
    }
    Unblock-File -Path $p -ErrorAction SilentlyContinue
}

function Invoke-Step {
    param(
        [Parameter(Mandatory=$true)][string]$ScriptPath,
        [Parameter(Mandatory=$true)][string]$ExcelPath,
        [Parameter(Mandatory=$true)][string]$StepName,
        [string]$SheetName
    )

    # Prefer system PowerShell
    $psExe = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    if (-not (Test-Path -LiteralPath $psExe)) { $psExe = "powershell.exe" }

    # Build args; quote paths safely
    $argsList = @(
        "-NoProfile",
        "-ExecutionPolicy", "Bypass",
        "-File", "`"$ScriptPath`"",
        "-excelPath", "`"$ExcelPath`""
    )
    if ($SheetName) {
        # Only include if the child script supports -sheetName
        $argsList += @("-sheetName", "`"$SheetName`"")
    }

    Write-Host "Launching $StepName ..."
    # IMPORTANT: don't use -NoNewWindow with -WindowStyle; keep -WindowStyle Hidden only
    $proc = Start-Process -FilePath $psExe -ArgumentList $argsList -WindowStyle Hidden -PassThru -Wait

    if ($proc.ExitCode -ne 0) {
        Write-Host "ERROR: $StepName failed with exit code $($proc.ExitCode)"
        exit $proc.ExitCode
    }
    Write-Host "$StepName completed (exit code 0)."
}

# ---- Run POS first in an isolated process ----
Invoke-Step -ScriptPath $ibPosScript -ExcelPath $filePath -StepName "IB_POS.ps1"
# If supported and needed:
# Invoke-Step -ScriptPath $ibPosScript -ExcelPath $filePath -StepName "IB_POS.ps1" -SheetName $posSheet

Start-Sleep -Seconds 1  # small pause (usually not required but harmless)

# ---- Run TRAN next in a new isolated process ----
Invoke-Step -ScriptPath $ibTrnScript -ExcelPath $filePath -StepName "IB_TRAN.ps1"
# If supported and needed:
# Invoke-Step -ScriptPath $ibTrnScript -ExcelPath $filePath -StepName "IB_TRAN.ps1" -SheetName $trnSheet

Write-Host "IB ingestion workflow completed successfully."
exit 0
