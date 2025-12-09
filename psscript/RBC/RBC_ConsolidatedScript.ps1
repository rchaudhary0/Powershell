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
Write-Host "Starting RBC ingestion workflow..."
Write-Host "TRN file: $trnPath"
Write-Host "POS file: $posPath"

# Unblock and run RBC_TRN.ps1
$rbcTrnScript = "C:\TradeBlotter\psscript\RBC\RBC_TRN.ps1"
Unblock-File -Path $rbcTrnScript
Write-Host "Launching For RBC Transaction Upload Process..."
& $rbcTrnScript -csvPath $trnPath

# Wait briefly to ensure TRN ingestion completes
Start-Sleep -Seconds 5

# Unblock and run ADM_POS.ps1
$rbcPosScript = "C:\TradeBlotter\psscript\RBC\RBC_POS.ps1"
Unblock-File -Path $rbcPosScript
Write-Host "Launching For RBC Valuation Upload Process..."
& $rbcPosScript -excelFile $posPath

Write-Host "RBC ingestion workflow completed."