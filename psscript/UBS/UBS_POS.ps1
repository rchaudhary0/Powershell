# UBS_POS.ps1
param (
    [string]$csvPath
)

# ================== CONFIGURATION ==================
if (-not $csvPath) {
    Write-Host "Usage: .\UBS_POS.ps1 -csvPath 'C:\path\to\SEC_POSITION.csv'"
    exit 1
}

if (-not (Test-Path $csvPath)) {
    Write-Host "ERROR: CSV file not found at path: $csvPath"
    exit 1
}

$logPath   = "C:\TradeBlotter\psscript\Logs\UBS_POS.log"
$tableName = "src.pos_ubs_staging"
$server    = "localhost"
$database  = "TradeBlotter_V2"
$user      = "Ezo_dbuser"
$password  = "Ezo098761234511"   



$ErrorActionPreference = "Stop"
[void][System.Reflection.Assembly]::LoadWithPartialName("System.Data")

# ================== LOGGING ==================
function Write-Log {
    param(
        [string]$Message
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "$timestamp`t$Message"

    Write-Host $line
    try {
        Add-Content -Path $logPath -Value $line
    } catch {
        Write-Host "WARNING: Failed to write to log file $logPath. $_"
    }
}

Write-Log "------------------------------------------------------------"
# Write-Log "Starting UBS_POS load for file: $csvPath"

# ================== LOAD CSV INTO DATATABLE ==================
try {
    Write-Log "Loading CSV data from $csvPath"
    $rows = Import-Csv -Path $csvPath

    if (-not $rows -or $rows.Count -eq 0) {
        Write-Log "ERROR: CSV appears to be empty."
        exit 1
    }

    # Build a DataTable with all columns as string
    $dt = New-Object System.Data.DataTable

    # Create columns from the first row's properties
    $firstRow = $rows[0]
    foreach ($prop in $firstRow.PSObject.Properties.Name) {
        [void]$dt.Columns.Add($prop, [string])
    }

    # Fill rows
    foreach ($row in $rows) {
        $dr = $dt.NewRow()
        foreach ($prop in $row.PSObject.Properties) {
            $value = $prop.Value
            if ($null -eq $value -or $value -eq "") {
                $dr[$prop.Name] = $null
            } else {
                $dr[$prop.Name] = $value.ToString().Trim()
            }
        }
        [void]$dt.Rows.Add($dr)
    }

    Write-Log "Loaded $($dt.Rows.Count) rows into Security Position."
} catch {
    Write-Log "ERROR while reading CSV or building DataTable: $_"
    exit 1
}

# ================== VALIDATE REQUIRED KEY COLUMNS ==================
$keyColumns = @(
    "PTFL_ID",
    "SECURITY_ID",
    "REPORTING_POSITION_REFERENCE",
    "SECURITY_CCY",
    "PTFL_ID1",
    "MARKET_PRICE_DATE"
)

foreach ($kc in $keyColumns) {
    if (-not $dt.Columns.Contains($kc)) {
        Write-Log "ERROR: Required key column '$kc' not found in CSV / DataTable."
        exit 1
    }
}

# ================== SQL CONNECTION & BULK OPERATIONS ==================
$connStr = "Server=$server;Database=$database;User ID=$user;Password=$password;"

$sqlConn = New-Object System.Data.SqlClient.SqlConnection($connStr)
try {
    # Write-Log "Opening SQL connection to $server / $database"
    $sqlConn.Open()

    # 1) Create temp table for keys (all as NVARCHAR, including date)
    $createTempSql = @"
IF OBJECT_ID('tempdb..#ubs_pos_keys') IS NOT NULL
    DROP TABLE #ubs_pos_keys;

CREATE TABLE #ubs_pos_keys (
    PTFL_ID                      NVARCHAR(255) NULL,
    SECURITY_ID                  NVARCHAR(255) NULL,
    REPORTING_POSITION_REFERENCE NVARCHAR(255) NULL,
    SECURITY_CCY                 NVARCHAR(50)  NULL,
    PTFL_ID1                     NVARCHAR(255) NULL,
    MARKET_PRICE_DATE            NVARCHAR(50)  NULL
);
"@

    $cmd = $sqlConn.CreateCommand()
    $cmd.CommandText = $createTempSql
    $cmd.ExecuteNonQuery() | Out-Null
    # Write-Log "Temporary key table #ubs_pos_keys created."

    # 2) Build a DataTable of distinct key combinations from $dt
    $dtKeys = $dt.DefaultView.ToTable($true, [string[]]$keyColumns)
    # Write-Log "Prepared key set with $($dtKeys.Rows.Count) distinct combinations."

    # 3) Bulk copy key set into #ubs_pos_keys
    $bulkKeys = New-Object System.Data.SqlClient.SqlBulkCopy($sqlConn)
    $bulkKeys.DestinationTableName = "#ubs_pos_keys"
    $bulkKeys.BatchSize = 10000

    foreach ($col in $dtKeys.Columns) {
        [void]$bulkKeys.ColumnMappings.Add($col.ColumnName, $col.ColumnName)
    }

    # Write-Log "Bulk inserting keys into #ubs_pos_keys"
    $bulkKeys.WriteToServer($dtKeys)
    $bulkKeys.Close()
    # Write-Log "Key set bulk insert completed."

    # 4) Delete existing rows from target table that match the incoming key set
    #    Compare everything as trimmed strings (no date conversion)
    $deleteSql = @"
DELETE tgt
FROM $tableName AS tgt
JOIN #ubs_pos_keys AS src
  ON ISNULL(LTRIM(RTRIM(tgt.PTFL_ID)), '')                      = ISNULL(LTRIM(RTRIM(src.PTFL_ID)), '')
 AND ISNULL(LTRIM(RTRIM(tgt.SECURITY_ID)), '')                  = ISNULL(LTRIM(RTRIM(src.SECURITY_ID)), '')
 AND ISNULL(LTRIM(RTRIM(tgt.REPORTING_POSITION_REFERENCE)), '') = ISNULL(LTRIM(RTRIM(src.REPORTING_POSITION_REFERENCE)), '')
 AND ISNULL(LTRIM(RTRIM(tgt.SECURITY_CCY)), '')                 = ISNULL(LTRIM(RTRIM(src.SECURITY_CCY)), '')
 AND ISNULL(LTRIM(RTRIM(tgt.PTFL_ID1)), '')                     = ISNULL(LTRIM(RTRIM(src.PTFL_ID1)), '')
 AND ISNULL(LTRIM(RTRIM(tgt.MARKET_PRICE_DATE)), '')            = ISNULL(LTRIM(RTRIM(src.MARKET_PRICE_DATE)), '');
"@

    $cmd.CommandText = $deleteSql
    $deleted = $cmd.ExecuteNonQuery()
    # Write-Log "Deleted $deleted existing rows from $tableName based on key fields."

    # 5) Bulk insert full incoming data into target table
    $bulkCopy = New-Object System.Data.SqlClient.SqlBulkCopy($sqlConn)
    $bulkCopy.DestinationTableName = $tableName
    $bulkCopy.BatchSize = 10000

    foreach ($col in $dt.Columns) {
        [void]$bulkCopy.ColumnMappings.Add($col.ColumnName, $col.ColumnName)
    }

    # Write-Log "Executing bulk insert into $tableName"
    $bulkCopy.WriteToServer($dt)
    $bulkCopy.Close()
    # Write-Log "Bulk insert completed for $tableName"

} catch {
    Write-Log "ERROR during SQL operations: $_"
    exit 1
} finally {
    if ($sqlConn.State -eq "Open") {
        $sqlConn.Close()
        # Write-Log "SQL connection closed."
    }
}

Write-Log "UBS_POS load completed successfully."
