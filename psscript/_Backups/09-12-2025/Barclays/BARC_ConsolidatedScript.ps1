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
Write-Host "Starting Bacrlays ingestion workflow..."
Write-Host "TRN file: $trnPath"
Write-Host "POS file: $posPath"

# Unblock and run BARC_TRN.ps1
$barcTrnScript = "C:\tradeblotter\psscript\Barclays\BARC_TRN.ps1"
Unblock-File -Path $barcTrnScript
Write-Host "Launching BARC_TRN.ps1..."
& $barcTrnScript -csvPath $trnPath

# Wait briefly to ensure TRN ingestion completes
Start-Sleep -Seconds 5

# Unblock and run BARC_POS.ps1
$barcPosScript = "C:\tradeblotter\psscript\Barclays\BARC_POS.ps1"
Unblock-File -Path $barcPosScript
Write-Host "Launching BARC_POS.ps1..."
& $barcPosScript -csvPath $posPath

Write-Host "Barclays ingestion workflow completed."