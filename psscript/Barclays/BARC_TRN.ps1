<#  BARC_TRN.ps1 — TRN loader; cleans BAL DT in-place and uses original CSV file  #>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$csvPath,

    [switch]$Truncate
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Data

# =============================
# CONFIGURATION
# =============================
$logPath   = "C:\TradeBlotter\psscript\Logs\BARC_TRN.log"
$tableName = "src.trn_barc_staging"   # schema.table
$server    = "localhost"
$database  = "TradeBlotter_V2"
$username  = "Ezo_dbuser"
$password  = "Ezo098761234511"


# Ensure log folder exists
$logFolder = Split-Path $logPath -Parent
if (-not (Test-Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
}

function Write-Log {
    param (
        [string]$Message
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $logPath -Value "$timestamp - $Message"
}

function Quote-SqlName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name
    )
    # Handles multi-part names like schema.table or db.schema.table
    $parts = $Name.Split('.')
    ($parts | ForEach-Object { "[" + $_.Replace("]", "]]") + "]" }) -join "."
}

# Optional: best-effort import, but DO NOT fail if it’s missing
try {
    if (-not (Get-Module -Name SqlServer -ListAvailable)) {
        if (Get-Module -Name SQLPS -ListAvailable) {
            Import-Module SQLPS -ErrorAction SilentlyContinue
        }
    }
    else {
        Import-Module SqlServer -ErrorAction SilentlyContinue
    }
}
catch {
    Write-Log "WARNING: Could not import SqlServer/SQLPS module explicitly. Details: $($_.Exception.Message)"
}

# Soft check for Invoke-Sqlcmd, no hard failure
if (-not (Get-Command Invoke-Sqlcmd -ErrorAction SilentlyContinue)) {
    Write-Log "WARNING: Invoke-Sqlcmd not found at script start. If this host normally has it, it may still load later; otherwise SQL operations will fail."
}

try {
    if (-not (Test-Path $csvPath)) {
        throw "CSV file not found: $csvPath"
    }

    Write-Log "Starting TRN ingestion for original file: $csvPath"

    # ---------------------------------------------------
    # Step 1: Read entire file
    # ---------------------------------------------------
    $allContent = Get-Content $csvPath

    if ($allContent.Count -lt 2) {
        throw "CSV file appears to have fewer than 2 lines (cannot find header): $csvPath"
    }

    $titleLine  = $allContent[0]
    $headerLine = $allContent[1]

    # Strip any UTF-8 BOM from header if present
    if ($headerLine.Length -gt 0 -and $headerLine[0] -eq [char]0xFEFF) {
        $headerLine = $headerLine.TrimStart([char]0xFEFF)
    }

    # Detect BAL DT column name from header (column 7 / index 6) for delete-before-insert logic
    $balDtColumnName = $null
    $rawHeaderCols = $headerLine.Trim('"').Split(',')
    $rawHeaderCols = $rawHeaderCols | ForEach-Object { $_.Trim('"').Trim() }
    if ($rawHeaderCols.Count -ge 7) {
        $balDtColumnName = $rawHeaderCols[6]
    }

    # Data rows start from index 2 (3rd physical line)
    $rows = $allContent | Select-Object -Skip 2

    Write-Log "Cleaning TRN data in memory (BAL DT normalisation) for in-place overwrite of: $csvPath"

    $processedRows = @()
    $balDtValues = @()
    $rowIndex = 0

    foreach ($line in $rows) {
        $rowIndex++

        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }

        # NOTE: simple CSV split; if Barclays ever uses commas in quoted fields,
        # this will need upgrading to a proper CSV parser.
        $fields = $line.Split(',')
        $cleanFields = $fields | ForEach-Object {
            $_.Trim('"')
        }

        # Normalise BAL DT (column 7, index 6) if present
        if ($cleanFields.Count -ge 7) {
            $rawDate = $cleanFields[6]

            if (-not [string]::IsNullOrWhiteSpace($rawDate)) {
                try {
                    $parsedDate = $null
                    $success    = $false

                    # Supported date formats from Barclays
                    $formats = @(
                        'dd/MM/yy',
                        'dd/MM/yyyy',
                        'dd-MM-yyyy',
                        'dd MMM yyyy',
                        'yyyy-MM-dd'
                    )

                    foreach ($fmt in $formats) {
                        try {
                            $parsedDate = [datetime]::ParseExact($rawDate.Trim(), $fmt, $null)
                            $success = $true
                            break
                        }
                        catch {
                            # try next format
                        }
                    }

                    if (-not $success) {
                        # Fallback: generic parse
                        try {
                            $parsedDate = [datetime]$rawDate
                            $success = $true
                        }
                        catch {
                            $success = $false
                        }
                    }

                    if ($success -and $parsedDate) {
                        $cleanFields[6] = $parsedDate.ToString('yyyy-MM-dd')
                        $balDtValues += $cleanFields[6]
                    }
                    else {
                        Write-Log "Row $rowIndex - Could not parse BAL DT '$rawDate'; leaving as-is"
                    }
                }
                catch {
                    Write-Log "Row $rowIndex - Failed to parse BAL DT '$rawDate' - $($_.Exception.Message)"
                }
            }
        }

        $processedRows += ($cleanFields -join ",")
    }

    Write-Log "TRN data cleaning completed. Processed rows: $($processedRows.Count)"

    # Collect distinct BAL DT values from this file for targeted delete-before-insert
    $distinctBalDates = $balDtValues | Sort-Object -Unique

    # ---------------------------------------------------
    # Step 2: OVERWRITE ORIGINAL CSV
    # ---------------------------------------------------
    [System.IO.File]::WriteAllLines(
        $csvPath,
        @($titleLine, $headerLine) + $processedRows,
        [System.Text.Encoding]::UTF8
    )

    Write-Log "Original TRN CSV overwritten in-place with cleaned data: $csvPath"

    # ---------------------------------------------------
    # Step 3: (Optional) truncate staging table
    # ---------------------------------------------------
    $quotedTableName = Quote-SqlName $tableName

    if ($Truncate.IsPresent) {
        $truncateQuery = "TRUNCATE TABLE $quotedTableName;"
        Write-Log "Truncating table $tableName before bulk insert"
        try {
            Invoke-Sqlcmd -Query $truncateQuery -ServerInstance $server -Database $database -UserName $username -Password $password
        }
        catch {
            Write-Log "ERROR truncating table $tableName - $($_.Exception.ToString())"
            throw
        }
    }

    # ---------------------------------------------------
    # Step 4: Build header-based column list, EXCLUDING UpdatedOn
    # ---------------------------------------------------
    $headerColumns = $headerLine.Trim('"').Split(',')
    $headerColumns = $headerColumns | ForEach-Object { $_.Trim('"').Trim() }
    $headerColumns = $headerColumns | Where-Object { $_ -ne '' -and $_ -ne 'UpdatedOn' }

    if (-not $headerColumns -or $headerColumns.Count -eq 0) {
        throw "No header columns detected in TRN CSV header line: '$headerLine'"
    }

    Write-Log "Detected header columns (excluding UpdatedOn): $($headerColumns -join ', ')"

    # SQL-quoted column names for final insert into staging table
    $columnListSql = ($headerColumns | ForEach-Object {
        "[" + $_.Replace("]", "]]") + "]"
    }) -join ", "

    # Temp table columns: F1..Fn as NVARCHAR(MAX)
    $colCount = $headerColumns.Count
    $tempCols = (1..$colCount | ForEach-Object { "[F$_] NVARCHAR(MAX)" }) -join ", "
    $selectList = (1..$colCount | ForEach-Object { "[F$_]" }) -join ", "

    # ---------------------------------------------------
    # Step 5: BULK INSERT into temp table, then INSERT into real table
    # ---------------------------------------------------
    $sqlPath = $csvPath.Replace("'", "''")

    # Step 5a: Delete existing TRN records for BAL DTs present in this file (if any)
    if ($distinctBalDates -and $distinctBalDates.Count -gt 0 -and $balDtColumnName) {
        $dateLiterals = $distinctBalDates | ForEach-Object { "'" + $_ + "'" }
        $dateList = $dateLiterals -join ","
        $deleteQuery = "DELETE FROM $quotedTableName WHERE [$balDtColumnName] IN ($dateList);"
        Write-Log ("Deleting existing TRN records from {0} where {1} IN ({2})" -f $tableName, $balDtColumnName, ($distinctBalDates -join ", "))
        try {
            Invoke-Sqlcmd -Query $deleteQuery -ServerInstance $server -Database $database -UserName $username -Password $password
        }
        catch {
            Write-Log "ERROR deleting existing TRN rows for BAL DTs - $($_.Exception.ToString())"
            throw
        }
    }
    else {
        Write-Log "No BAL DT values or column name detected; skipping delete of existing TRN records."
    }

    $bulkInsertQuery = @"
SET NOCOUNT ON;

IF OBJECT_ID('tempdb..#barc_bulktmp') IS NOT NULL
    DROP TABLE #barc_bulktmp;

CREATE TABLE #barc_bulktmp (
    $tempCols
);

DECLARE @rows INT;

BULK INSERT #barc_bulktmp
FROM '$sqlPath'
WITH (
    FIELDTERMINATOR = ',',
    ROWTERMINATOR  = '0x0A',
    FIRSTROW       = 3,
    CODEPAGE       = '65001'
);

SET @rows = @@ROWCOUNT;

INSERT INTO $quotedTableName
(
    $columnListSql
)
SELECT
    $selectList
FROM #barc_bulktmp;

PRINT 'ROWS_LOADED=' + CAST(@rows AS varchar(20));
"@

    Write-Log "Bulk insert SQL prepared:"
    Write-Log $bulkInsertQuery
    Write-Log "Executing bulk insert into $database.$tableName"

    try {
        $result = Invoke-Sqlcmd -Query $bulkInsertQuery -ServerInstance $server -Database $database -UserName $username -Password $password -Verbose 4>&1

        $rowsLoadedLine = $result | Where-Object { $_ -match 'ROWS_LOADED=' } | Select-Object -First 1
        if ($rowsLoadedLine) {
            Write-Log "BULK INSERT completed. $rowsLoadedLine"
        }
        else {
            Write-Log "BULK INSERT completed, but no ROWS_LOADED marker was found in output."
        }
    }
    catch {
        Write-Log "ERROR during BULK INSERT - $($_.Exception.ToString())"
        throw
    }

    Write-Log "BARC_TRN.ps1 completed successfully for $csvPath"
}
catch {
    $err = $_.Exception.ToString()
    Write-Log "ERROR (outer catch): $err"
    throw
}
