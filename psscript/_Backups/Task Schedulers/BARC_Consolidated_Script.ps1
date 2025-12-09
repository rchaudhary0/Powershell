[CmdletBinding()]
param ()

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

# Absolute folders where the CSVs are placed
$balancesFolder     = "C:\TradeBlotter\psscript\Barclays\Balances"
$transactionsFolder = "C:\TradeBlotter\psscript\Barclays\Transactions"

# Absolute script paths
$barcPosScript = "C:\TradeBlotter\psscript\Barclays\BARC_POS.ps1"
$barcTrnScript = "C:\TradeBlotter\psscript\Barclays\BARC_TRN.ps1"

# Today's date in dd MMM yyyy format (e.g. "13 Nov 2025")
$todayString = (Get-Date).ToString("dd MMM yyyy")

# Filters
$balancesFilter     = "$todayString*.csv"
$transactionsFilter = "$todayString*.csv"

# Logging folder
$logFolder = "C:\TradeBlotter\psscript\Logs"
if (-not (Test-Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
}
$logFile = Join-Path $logFolder ("BARC_Consolidated_{0}.log" -f (Get-Date -Format "yyyyMMdd_HHmmss"))

$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------------------
# Helper Functions
# ---------------------------------------------------------------------------

function Write-Log {
    param(
        [string]$Message,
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
        [string]$Folder,
        [string]$Filter,
        [string]$Description
    )

    Write-Log "Searching for $Description file: Folder='$Folder' Filter='$Filter' (today: $todayString)" "INFO"

    if (-not (Test-Path $Folder)) {
        throw "$Description folder does not exist: $Folder"
    }

    $files = Get-ChildItem -Path $Folder -Filter $Filter -File |
             Sort-Object LastWriteTime -Descending

    if (-not $files -or $files.Count -eq 0) {
        throw "No $Description file found for today ($todayString) in '$Folder'"
    }

    Write-Log "Candidate $Description files (sorted by LastWriteTime DESC):" "DEBUG"
    foreach ($f in $files) {
        Write-Log " - $($f.FullName) (LastWriteTime: $($f.LastWriteTime))" "DEBUG"
    }

    $latest = $files | Select-Object -First 1

    Write-Log "$Description selected: $($latest.FullName)" "INFO"
    Write-Log "$Description LastWriteTime: $($latest.LastWriteTime)" "INFO"

    return $latest.FullName
}

function Normalize-DateColumnToIsoInPlace {
    param(
        [Parameter(Mandatory = $true)][string]$InputPath,
        [Parameter(Mandatory = $true)][string]$DateColumnName
    )

    if (-not (Test-Path $InputPath)) {
        throw "Input CSV not found: $InputPath"
    }

    Write-Log "Normalising date column '$DateColumnName' in-place in '$InputPath' to yyyy-MM-dd" "INFO"

    $rows = Import-Csv -Path $InputPath

    if (-not $rows) {
        Write-Log "No rows found in $InputPath; skipping date normalisation." "WARN"
        return
    }

    # Check column exists
    if (-not ($rows[0].PSObject.Properties.Name -contains $DateColumnName)) {
        Write-Log "Column '$DateColumnName' not found in CSV. Skipping normalisation for this file." "WARN"
        return
    }

    $total     = 0
    $converted = 0
    $failed    = 0

    foreach ($row in $rows) {
        $total++
        $value = $row.$DateColumnName

        if ([string]::IsNullOrWhiteSpace($value)) {
            continue
        }

        $parsed  = $null
        $success = $false

        # Try several common formats; adjust if needed
        $formats = @(
            'dd/MM/yyyy',
            'dd-MM-yyyy',
            'dd MMM yyyy',
            'yyyy-MM-dd',
            'dd/MM/yy',
            'dd-MM-yy'
        )

        foreach ($fmt in $formats) {
            try {
                $parsed = [datetime]::ParseExact($value.Trim(), $fmt, $null)
                $success = $true
                break
            }
            catch {
                # Try next
            }
        }

        if (-not $success) {
            # Fallback: generic parse
            try {
                $parsed = [datetime]$value
                $success = $true
            }
            catch {
                $success = $false
            }
        }

        if ($success -and $parsed) {
            $row.$DateColumnName = $parsed.ToString('yyyy-MM-dd')
            $converted++
        }
        else {
            $failed++
            if ($failed -le 5) {
                Write-Log "WARN: Could not parse date '$value' in column '$DateColumnName' (row approx $total)" "WARN"
            }
        }
    }

    Write-Log "Date normalisation summary for '$InputPath': Total rows=$total, Converted=$converted, Failed=$failed" "INFO"

    # Overwrite original file in-place – NO new/cleaned file created
    $rows | Export-Csv -Path $InputPath -NoTypeInformation -Encoding UTF8

    Write-Log "In-place date normalisation completed for: $InputPath" "INFO"
}

# ---------------------------------------------------------------------------
# Main Script
# ---------------------------------------------------------------------------

Write-Log "---------------- BARC Consolidated Script START ----------------"
Write-Log "Balances folder      : $balancesFolder (filter: $balancesFilter)" "DEBUG"
Write-Log "Transactions folder  : $transactionsFolder (filter: $transactionsFilter)" "DEBUG"
Write-Log "BARC_POS.ps1 path    : $barcPosScript" "DEBUG"
Write-Log "BARC_TRN.ps1 path    : $barcTrnScript" "DEBUG"
Write-Log "Log file             : $logFile" "DEBUG"

$jobFailed        = $false
$balancesFile     = $null
$transactionsFile = $null

# 1. Pick latest Balances file (for today)
try {
    $balancesFile = Get-LatestFileForToday -Folder $balancesFolder -Filter $balancesFilter -Description "Balances"
}
catch {
    Write-Log "ERROR selecting Balances file: $($_.Exception.Message)" "ERROR"
    $jobFailed = $true
}

# 2. Pick latest Transactions file (for today)
try {
    $transactionsFile = Get-LatestFileForToday -Folder $transactionsFolder -Filter $transactionsFilter -Description "Transactions"
}
catch {
    Write-Log "ERROR selecting Transactions file: $($_.Exception.Message)" "ERROR"
    $jobFailed = $true
}

# 3. Normalise BAL DT in Balances CSV in-place (yyyy-MM-dd)
if (-not $jobFailed -and $balancesFile) {
    try {
        Normalize-DateColumnToIsoInPlace -InputPath $balancesFile -DateColumnName 'BAL DT'
    }
    catch {
        Write-Log "ERROR during date normalisation of Balances file: $($_.Exception.Message)" "ERROR"
        # We still continue to run; SQL may give more detailed error
    }
}

# 4. Execute processing only if selection succeeded
if (-not $jobFailed) {
    try {
        # --- Balances via BARC_POS.ps1 ---
        if (-not (Test-Path $barcPosScript)) {
            throw "BARC_POS.ps1 not found at path: $barcPosScript"
        }

        Write-Log "Processing Balances CSV using BARC_POS.ps1" "INFO"
        Write-Log "Balances file (used): $balancesFile" "INFO"
        $global:LASTEXITCODE = 0
        & $barcPosScript -csvPath $balancesFile
        if ($global:LASTEXITCODE -ne $null -and $global:LASTEXITCODE -ne 0) {
            throw "BARC_POS.ps1 returned non-zero exit code: $($global:LASTEXITCODE)"
        }

        Start-Sleep -Seconds 2

        # --- Transactions via BARC_TRN.ps1 ---
        if (-not (Test-Path $barcTrnScript)) {
            throw "BARC_TRN.ps1 not found at path: $barcTrnScript"
        }

        Write-Log "Processing Transactions CSV using BARC_TRN.ps1" "INFO"
        Write-Log "Transactions file: $transactionsFile" "INFO"
        $global:LASTEXITCODE = 0
        & $barcTrnScript -csvPath $transactionsFile
        if ($global:LASTEXITCODE -ne $null -and $global:LASTEXITCODE -ne 0) {
            throw "BARC_TRN.ps1 returned non-zero exit code: $($global:LASTEXITCODE)"
        }

        Write-Log "BARC processing completed successfully." "INFO"
    }
    catch {
        $msg = $_.Exception.Message

        if ($msg -like "*Bulk load data conversion error*") {
            Write-Log "DETECTED SQL BULK LOAD DATA CONVERSION ERROR" "ERROR"
            Write-Log "Raw SQL error: $msg" "ERROR"
            Write-Log @"
Friendly hint:
 - SQL Server still encountered a value it could not convert.
 - Check the BAL DT column in: $balancesFile
 - Confirm all values are valid dates after normalisation to yyyy-MM-dd.
"@ "ERROR"
        }
        else {
            Write-Log "ERROR during BARC processing: $msg" "ERROR"
        }

        $jobFailed = $true
    }
}

# 5. Final status
if ($jobFailed) {
    Write-Log "STATUS: FAILED" "ERROR"
    Write-Log "---------------- BARC Consolidated Script END (FAILED) ----------------"
    exit 1
}
else {
    Write-Log "STATUS: SUCCESS" "INFO"
    Write-Log "---------------- BARC Consolidated Script END (SUCCESS) ----------------"
    exit 0
}
