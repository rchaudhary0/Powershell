[CmdletBinding()]
param ()

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

# Folder where UBS files live
$ubsFolder = "C:\TradeBlotter\psscript\UBS"

# The two UBS processing scripts
$trxScript      = "C:\TradeBlotter\psscript\UBS\UBS_TRN.ps1"
$positionScript = "C:\TradeBlotter\psscript\UBS\UBS_POS.ps1"   # adjust if needed

# "Current date" pattern (e.g. 2025-10-15)
$today       = Get-Date
$todayString = $today.ToString("yyyy-MM-dd")

# File filters for TODAY'S files
# e.g. "2025-10-15 SEC_TRX.csv" and "2025-10-15 SEC_POSITION.csv"
$trxFilter      = "$todayString SEC_TRX*.csv"
$positionFilter = "$todayString SEC_POSITION*.csv"

# Logging folder
$logFolder = "C:\TradeBlotter\psscript\Logs"
if (-not (Test-Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
}
$logFile = Join-Path $logFolder ("UBS_Consolidated_{0}.log" -f (Get-Date -Format "yyyyMMdd_HHmmss"))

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

function Get-LatestFileForToday {
    param(
        [Parameter(Mandatory = $true)][string]$Folder,
        [Parameter(Mandatory = $true)][string]$Filter,
        [Parameter(Mandatory = $true)][string]$Description
    )

    Write-Log "Looking for $Description file for today in '$Folder' with filter '$Filter'..." "DEBUG"

    if (-not (Test-Path $Folder)) {
        throw "$Description folder does not exist: $Folder"
    }

    $files = Get-ChildItem -Path $Folder -Filter $Filter -File |
             Sort-Object LastWriteTime -Descending

    if (-not $files -or $files.Count -eq 0) {
        throw "No $Description files for today ($todayString) found in $Folder matching filter '$Filter'"
    }

    $latest = $files | Select-Object -First 1
    Write-Log "$Description file selected: $($latest.FullName)" "INFO"
    return $latest.FullName
}

function Invoke-UbsScriptWithFile {
    param(
        [Parameter(Mandatory = $true)][string]$ScriptPath,
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string]$Description,
        [string[]]$PreferredParams
    )

    if (-not (Test-Path $ScriptPath)) {
        throw "$Description script not found: $ScriptPath"
    }

    Write-Log "Unblocking $Description script: $ScriptPath" "DEBUG"
    Unblock-File -Path $ScriptPath

    # Inspect parameters of the script to choose the right one
    $cmd = Get-Command $ScriptPath -ErrorAction Stop
    $paramName = $null

    foreach ($p in $PreferredParams) {
        if ($cmd.Parameters.ContainsKey($p)) {
            $paramName = $p
            break
        }
    }

    if (-not $paramName) {
        throw "$Description script '$ScriptPath' does not define an expected parameter. Tried: $($PreferredParams -join ', ')"
    }

    Write-Log "$Description script parameter chosen: -$paramName" "DEBUG"

    $splat = @{}
    $splat[$paramName] = $FilePath

    # Important: reset LASTEXITCODE before running, for external tools
    $global:LASTEXITCODE = 0

    Write-Log "Executing $Description script '$ScriptPath' with $paramName = '$FilePath'..." "INFO"
    & $ScriptPath @splat

    # Capture exit code (may be $null for pure PowerShell scripts)
    $exitCode = $global:LASTEXITCODE
    Write-Log "$Description script finished with exit code: $exitCode" "DEBUG"

    # Only treat as failure if exit code is actually set and non-zero
    if ($exitCode -ne $null -and $exitCode -ne 0) {
        throw "$Description script '$ScriptPath' returned non-zero exit code: $exitCode"
    }

    # If the script threw an error, it would have been caught by the caller's try/catch
}

# ---------------------------------------------------------------------------
# Main Script Logic
# ---------------------------------------------------------------------------

Write-Log "---------------- UBS Consolidated Script START ----------------"
Write-Log "UBS folder          : $ubsFolder"           "DEBUG"
Write-Log "Today's date string : $todayString"        "DEBUG"
Write-Log "TRX filter          : $trxFilter"          "DEBUG"
Write-Log "POSITION filter     : $positionFilter"     "DEBUG"
Write-Log "TRN script path     : $trxScript"          "DEBUG"
Write-Log "POSITION script path: $positionScript"     "DEBUG"
Write-Log "Log file            : $logFile"            "DEBUG"

$jobFailed   = $false
$trxFilePath = $null
$posFilePath = $null

# 1) Locate today's TRX & POSITION files
try {
    $trxFilePath = Get-LatestFileForToday -Folder $ubsFolder -Filter $trxFilter -Description "TRX"
    $posFilePath = Get-LatestFileForToday -Folder $ubsFolder -Filter $positionFilter -Description "POSITION"
}
catch {
    $jobFailed = $true
    Write-Log "ERROR locating today's files: $($_.Exception.Message)" "ERROR"
}

# 2) Run processing scripts
if (-not $jobFailed) {
    try {
        Write-Log "Starting UBS processing..." "INFO"
        Write-Log "TRX file to process      : $trxFilePath" "INFO"
        Write-Log "POSITION file to process : $posFilePath" "INFO"

        # TRN script: try csvPath, trxFile, Path (in that order)
        Invoke-UbsScriptWithFile `
            -ScriptPath $trxScript `
            -FilePath $trxFilePath `
            -Description "TRN" `
            -PreferredParams @('csvPath','trxFile','Path')

        Start-Sleep -Seconds 2

        # POSITION script: try csvPath, positionFile, excelFile, Path
        Invoke-UbsScriptWithFile `
            -ScriptPath $positionScript `
            -FilePath $posFilePath `
            -Description "POSITION" `
            -PreferredParams @('csvPath','positionFile','excelFile','Path')

        Write-Log "UBS processing completed successfully." "INFO"
    }
    catch {
        $jobFailed = $true
        Write-Log "ERROR during UBS processing: $($_.Exception.Message)" "ERROR"
        if ($_.ScriptStackTrace) {
            Write-Log "Stack trace: $($_.ScriptStackTrace)" "DEBUG"
        }
    }
}

# 3) Final status & exit code
if ($jobFailed) {
    Write-Log "STATUS: FAILED" "ERROR"
    Write-Log "---------------- UBS Consolidated Script END (FAILED) ----------------"
    exit 1
}
else {
    Write-Log "STATUS: SUCCESS" "INFO"
    Write-Log "---------------- UBS Consolidated Script END (SUCCESS) ----------------"
    exit 0
}
