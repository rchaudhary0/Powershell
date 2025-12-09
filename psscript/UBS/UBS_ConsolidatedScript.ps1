# Launch RBC_TRN.ps1
#Unblock-File -Path "C:\TradeBlotter\psscript\UBS\UBS_TRN.ps1"


# Wait briefly to ensure file conversion completes
#Start-Sleep -Seconds 5
#Unblock-File -Path "C:\TradeBlotter\psscript\UBS\UBS_POS.ps1"
# Launch RBC_POS.ps1 with error capture
#Start-Job -ScriptBlock {
#    try {
#        & "C:\TradeBlotter\psscript\UBS\UBS_POS.ps1"
#    } catch {
#        Write-Output "RBC_POS.ps1 failed: $_"
#    }
#}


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
Write-Host "Starting UBS ingestion workflow..."
Write-Host "TRN file: $trnPath"
Write-Host "POS file: $posPath"

# Unblock and run UBS_TRN.ps1
$admTrnScript = "C:\TradeBlotter\psscript\UBS\UBS_TRN.ps1"
Unblock-File -Path $admTrnScript
Write-Host "Launching UBS_TRN.ps1..."
& $admTrnScript -csvPath $trnPath

# Wait briefly to ensure TRN ingestion completes
Start-Sleep -Seconds 5

# Unblock and run UBS_POS.ps1
$admPosScript = "C:\TradeBlotter\psscript\UBS\UBS_POS.ps1"
Unblock-File -Path $admPosScript
Write-Host "Launching UBS_POS.ps1..."
& $admPosScript -csvPath $posPath

Write-Host "UBS ingestion workflow completed."