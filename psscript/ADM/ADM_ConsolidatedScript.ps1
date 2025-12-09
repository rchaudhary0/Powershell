param (
    [Parameter(Mandatory = $true)]
    [string]$trnPath,

    [Parameter(Mandatory = $true)]
    [string]$posPath
)

# Validate both paths
if (-not (Test-Path $trnPath)) {
    Write-Host "ERROR: TRN CSV file not found at path: $trnPath"
    exit 1
}
if (-not (Test-Path $posPath)) {
    Write-Host "ERROR: POS CSV file not found at path: $posPath"
    exit 1
}

# Log start
Write-Host "Starting ADM ingestion workflow..."
Write-Host "TRN file: $trnPath"
Write-Host "POS file: $posPath"

# Unblock and run ADM_TRN.ps1
$admTrnScript = "C:\TradeBlotter\psscript\ADM\ADM_TRN.ps1"
Unblock-File -Path $admTrnScript
Write-Host "Launching ADM_TRN.ps1..."
& $admTrnScript -csvPath $trnPath

# Wait briefly to ensure TRN ingestion completes
Start-Sleep -Seconds 5

# Unblock and run ADM_POS.ps1
$admPosScript = "C:\TradeBlotter\psscript\ADM\ADM_POS.ps1"
Unblock-File -Path $admPosScript
Write-Host "Launching ADM_POS.ps1..."
& $admPosScript -csvPath $posPath

Write-Host "ADM ingestion workflow completed."