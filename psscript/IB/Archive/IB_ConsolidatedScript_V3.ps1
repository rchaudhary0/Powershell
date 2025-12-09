param (
    [Parameter(Mandatory = $true)]
    [string]$filePath
)

# Validate both paths
if (-not (Test-Path $filePath)) {
    Write-Host "ERROR: IB excel file not found at path: $filePath"
    exit 1
}
#Write-Host $filePath
#exit 1
#if (-not (Test-Path $posPath)) {
#    Write-Host "ERROR: IB POS excel file not found at path: $posPath"
#    exit 1
#}

# Log start
Write-Host "Starting IB ingestion workflow..."
Write-Host "TRN file: $filePath"
Write-Host "POS file: $filePath"

# Unblock and run IB_TRN.ps1
$ibTrnScript = "C:\psscript\IB\IB_TRAN.ps1"
Unblock-File -Path $ibTrnScript
Write-Host "Launching IB_TRN.ps1..."
& $ibTrnScript -excelPath $filePath

# Wait briefly to ensure TRN ingestion completes
Start-Sleep -Seconds 5

# Unblock and run IB_POS.ps1
$ibPosScript = "C:\psscript\IB\IB_POS.ps1"
Unblock-File -Path $ibPosScript
Write-Host "Launching IB_POS.ps1..."
& $ibPosScript -excelPath $filePath

Write-Host "IB ingestion workflow completed."