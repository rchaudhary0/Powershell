[CmdletBinding()]
param ()

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

# Input folders (fixed paths as requested)
$trnFolder = "C:\TradeBlotter\psscript\RBC\Transactions"
$trnFilter = "*TRN.csv"      # e.g. "2025-10-31 TRN.csv"

$posFolder = "C:\TradeBlotter\psscript\RBC\Valuations"
$posFilter = "*.xlsx"        # e.g. "SOM-99_VALXL_20251112.XLSx"

# Child script paths
$rbcTrnScript = "C:\TradeBlotter\psscript\RBC\Archive\RBC_TRN.ps1"
$rbcPosScript = "C:\TradeBlotter\psscript\RBC\Archive\RBC_POS.ps1"

# Logging folder (always here)
$logFolder = "C:\TradeBlotter\psscript\Logs"
if (-not (Test-Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
}
$logFile = Join-Path $logFolder ("RBC_Consolidated_{0}.log" -f (Get-Date -Format "yyyyMMdd_HHmmss"))

# Make non-terminating errors throw exceptions
$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet("INFO","WARN","ERROR","DEBUG")]
        [string]$Level = "INFO"
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[{0}] [{1}] {2}" -f $timestamp, $Level, $Message

    Write-Host $line
    $line | Out-File -FilePath $logFile -Encoding UTF8 -Append
}

function Get-LatestFile {
    param(
        [Parameter(Mandatory = $true)][string]$Folder,
        [Parameter(Mandatory = $true)][string]$Filter,
        [Parameter(Mandatory = $true)][string]$Description
    )

    Write-Log "Looking for latest $Description file in '$Folder' with filter '$Filter'..." "DEBUG"

    if (-not (Test-Path $Folder)) {
        throw "$Description folder does not exist: $Folder"
    }

    $files = Get-ChildItem -Path $Folder -Filter $Filter -File |
             Sort-Object LastWriteTime -Descending

    if (-not $files -or $files.Count -eq 0) {
        throw "No $Description files found in $Folder matching filter '$Filter'"
    }

    $latest = $files | Select-Object -First 1
    Write-Log "$Description file selected: $($latest.FullName)" "INFO"
    return $latest.FullName
}

# ---------------------------------------------------------------------------
# Main Script Logic
# ---------------------------------------------------------------------------

Write-Log "---------------- RBC Consolidated Script START ----------------"
Write-Log "TRN folder: $trnFolder (filter: $trnFilter)" "DEBUG"
Write-Log "POS folder: $posFolder (filter: $posFilter)" "DEBUG"
Write-Log "RBC_TRN.ps1 path: $rbcTrnScript" "DEBUG"
Write-Log "RBC_POS.ps1 path: $rbcPosScript" "DEBUG"
Write-Log "Log file: $logFile" "DEBUG"

$jobFailed       = $false
$resolvedTrnPath = $null
$resolvedPosPath = $null

# 1) Locate latest files
try {
    $resolvedTrnPath = Get-LatestFile -Folder $trnFolder -Filter $trnFilter -Description "TRN"
    $resolvedPosPath = Get-LatestFile -Folder $posFolder -Filter $posFilter -Description "POS"
}
catch {
    $jobFailed = $true
    Write-Log "ERROR locating files: $($_.Exception.Message)" "ERROR"
}

# 2) Run ingestion scripts
if (-not $jobFailed) {
    try {
        Write-Log "Starting ingestion..."
        Write-Log "TRN file to process: $resolvedTrnPath" "INFO"
        Write-Log "POS file to process: $resolvedPosPath" "INFO"

        # ---- RBC_TRN.ps1 ----
        if (-not (Test-Path $rbcTrnScript)) {
            throw "RBC_TRN.ps1 not found at path: $rbcTrnScript"
        }

        Write-Log "Unblocking RBC_TRN.ps1..." "DEBUG"
        Unblock-File -Path $rbcTrnScript

        Write-Log "Executing RBC_TRN.ps1 with -csvPath '$resolvedTrnPath'..." "INFO"
        & $rbcTrnScript -csvPath $resolvedTrnPath
        $trnExit = $LASTEXITCODE
        Write-Log "RBC_TRN.ps1 finished with exit code: $trnExit" "DEBUG"
        if ($trnExit -ne 0) {
            throw "RBC_TRN.ps1 returned non-zero exit code: $trnExit"
        }

        Start-Sleep -Seconds 3

        # ---- RBC_POS.ps1 ----
        if (-not (Test-Path $rbcPosScript)) {
            throw "RBC_POS.ps1 not found at path: $rbcPosScript"
        }

        Write-Log "Unblocking RBC_POS.ps1..." "DEBUG"
        Unblock-File -Path $rbcPosScript

        Write-Log "Executing RBC_POS.ps1 with -excelFile '$resolvedPosPath'..." "INFO"
        & $rbcPosScript -excelFile $resolvedPosPath
        $posExit = $LASTEXITCODE
        Write-Log "RBC_POS.ps1 finished with exit code: $posExit" "DEBUG"
        if ($posExit -ne 0) {
            throw "RBC_POS.ps1 returned non-zero exit code: $posExit"
        }

        Write-Log "Ingestion completed successfully." "INFO"
    }
    catch {
        $jobFailed = $true
        Write-Log "ERROR during ingestion: $($_.Exception.Message)" "ERROR"
        if ($_.ScriptStackTrace) {
            Write-Log "Stack trace: $($_.ScriptStackTrace)" "DEBUG"
        }
    }
}

# 3) Final status & exit code
if ($jobFailed) {
    Write-Log "STATUS: FAILED" "ERROR"
    Write-Log "---------------- RBC Consolidated Script END (FAILED) ----------------"
    exit 1
}
else {
    Write-Log "STATUS: SUCCESS" "INFO"
    Write-Log "---------------- RBC Consolidated Script END (SUCCESS) ----------------"
    exit 0
}
