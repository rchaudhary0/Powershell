# ==============================
#  CONFIGURATION
# ==============================

# Folder where ADM files are dropped
$admFolder = "C:\TradeBlotter\psscript\ADM"

# File patterns
$trnPattern = "*.adatdtn.csv"
$posPattern = "*.adatpos.csv"

# Paths to child scripts
$admTrnScript = "C:\TradeBlotter\psscript\ADM\ADM_TRN.ps1"
$admPosScript = "C:\TradeBlotter\psscript\ADM\ADM_POS.ps1"

# ==============================
#  HELPER: Get latest file (prefer today)
# ==============================

function Get-LatestFileByPattern {
    param (
        [string]$Folder,
        [string]$Pattern
    )

    if (-not (Test-Path $Folder)) {
        Write-Host "ERROR: Folder not found: $Folder"
        return $null
    }

    $today = (Get-Date).Date

    # Get today's files matching pattern
    $todaysFiles = Get-ChildItem -Path $Folder -File -Filter $Pattern |
                   Where-Object { $_.LastWriteTime.Date -eq $today } |
                   Sort-Object LastWriteTime -Descending

    if ($todaysFiles.Count -gt 0) {
        return $todaysFiles[0]   # Latest file today
    }

    # Fallback: latest file at all
    $latest = Get-ChildItem -Path $Folder -File -Filter $Pattern |
              Sort-Object LastWriteTime -Descending |
              Select-Object -First 1

    return $latest
}

# ==============================
#  PICK LATEST TRN + POS FILES
# ==============================

$trnFile = Get-LatestFileByPattern -Folder $admFolder -Pattern $trnPattern
if (-not $trnFile) {
    Write-Host "ERROR: No TRN files found matching pattern '$trnPattern' in '$admFolder'"
    exit 1
}

$posFile = Get-LatestFileByPattern -Folder $admFolder -Pattern $posPattern
if (-not $posFile) {
    Write-Host "ERROR: No POS files found matching pattern '$posPattern' in '$admFolder'"
    exit 1
}

$trnFullPath = $trnFile.FullName
$posFullPath = $posFile.FullName

Write-Host "----------------------------------------"
Write-Host "Starting ADM ingestion workflow..."
Write-Host "TRN file selected: $trnFullPath  (LastWriteTime = $($trnFile.LastWriteTime))"
Write-Host "POS file selected: $posFullPath  (LastWriteTime = $($posFile.LastWriteTime))"
Write-Host "----------------------------------------"

# ==============================
#  RUN TRN SCRIPT
# ==============================

if (-not (Test-Path $admTrnScript)) {
    Write-Host "ERROR: ADM_TRN script not found at: $admTrnScript"
    exit 1
}

Unblock-File -Path $admTrnScript
Write-Host "Launching ADM_TRN.ps1..."
& $admTrnScript -csvPath $trnFullPath

Start-Sleep -Seconds 5

# ==============================
#  RUN POS SCRIPT
# ==============================

if (-not (Test-Path $admPosScript)) {
    Write-Host "ERROR: ADM_POS script not found at: $admPosScript"
    exit 1
}

Unblock-File -Path $admPosScript
Write-Host "Launching ADM_POS.ps1..."
& $admPosScript -csvPath $posFullPath

Write-Host "ADM ingestion workflow completed."
Write-Host "----------------------------------------"
