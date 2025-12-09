<#
.SYNOPSIS
    RBC POS valuation import from Excel into SQL staging table.

.DESCRIPTION
    - Reads Excel sheet 'VALXL_SOM-99'
    - Finds VALN_DATE from Excel
    - Deletes existing records for that VALN_DATE from src.POS_RBC_Staging
    - Bulk inserts all rows from the Excel sheet
    - Writes a final summary log file to C:\TradeBlotter\psscript\Logs
    - Displays total inserted records and other info on screen
#>

param (
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$excelFile
)

# ==============================
# CONFIG
# ==============================
$sheetName    = "VALXL_SOM-99"
$serverName   = "localhost"
$databaseName = "TradeBlotter_V2"
$tableName    = "src.POS_RBC_Staging"   # schema.table
$user         = "Ezo_dbuser"
$password     = "Ezo098761234511"


# Destination column list in SQL table
[string[]]$destColumns = @(
    'CUST_NO',
    'CUST_NAME',
    'PORT_NO',
    'PORT_CCY',
    'ITEM_CCY',
    'ITEM_DESC',
    'HOLDING',
    'STOCK_COST',
    'BOOK_COST',
    'STOCK_VALU',
    'BOOK_VALUE',
    'STOCK_PL',
    'BOOK_PL',
    'ACC_INT_SK',
    'VALN_DATE',
    'SEC_TYPE',
    'LAST_PRICE',
    'BK_ACC_INT',
    'ISIN',
    'RATE',
    'SECT_TICKER_CODE',
    'REDDATE',
    'ID',
    'PRICE_DATE'
)

# ==============================
# FINAL LOG FILE CONFIG
# ==============================
$logFolder = "C:\TradeBlotter\psscript\Logs"

if (-not (Test-Path -Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
}

$logFile = Join-Path $logFolder ("RBC_POS_LOG_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))

# ==============================
# BASIC VALIDATION
# ==============================
if (-not (Test-Path -Path $excelFile)) {
    "[$(Get-Date)] ERROR: Excel file not found: $excelFile" | Out-File -FilePath $logFile -Encoding UTF8
    exit 1
}

$extension = [System.IO.Path]::GetExtension($excelFile).ToLowerInvariant()

switch ($extension) {
    ".xls"  { $extendedProps = "Excel 8.0;HDR=YES;IMEX=1;" }
    ".xlsx" { $extendedProps = "Excel 12.0 Xml;HDR=YES;IMEX=1;" }
    ".xlsm" { $extendedProps = "Excel 12.0 Macro;HDR=YES;IMEX=1;" }
    ".xltx" { $extendedProps = "Excel 12.0 Xml;HDR=YES;IMEX=1;" }
    ".xltm" { $extendedProps = "Excel 12.0 Macro;HDR=YES;IMEX=1;" }
    default {
        "[$(Get-Date)] ERROR: Unsupported file type '$extension'" | Out-File -FilePath $logFile -Encoding UTF8
        exit 1
    }
}

# ==============================
# CONNECTION STRINGS
# ==============================
$excelConnString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$excelFile;Extended Properties='$extendedProps'"
$sqlConnString   = "Server=$serverName;Database=$databaseName;User ID=$user;Password=$password;"

# ==============================
# SETUP .NET TYPES
# ==============================
Add-Type -AssemblyName "System.Data"

# ==============================
# STATE VARIABLES
# ==============================
$excelConn    = $null
$excelCmd     = $null
$excelReader  = $null
$sqlConn      = $null
$bulkCopy     = $null
$valnDate     = $null
$deletedRows  = 0
$insertedRows = 0
$status       = "UNKNOWN"

try {
    # ==========================
    # OPEN EXCEL & READ VALN_DATE
    # ==========================
    $excelConn = New-Object System.Data.OleDb.OleDbConnection($excelConnString)
    $excelConn.Open()

    # Read a VALN_DATE from any row that has it
    $valDateCmd = $excelConn.CreateCommand()
    $valDateCmd.CommandText = "SELECT TOP 1 VALN_DATE FROM [$sheetName`$] WHERE VALN_DATE IS NOT NULL"
    $valObj = $valDateCmd.ExecuteScalar()

    if ($valObj -ne $null -and $valObj -ne [DBNull]::Value) {
        $valnDate = [datetime]$valObj
    }

    # ==========================
    # READ FULL EXCEL DATA
    # ==========================
    $excelCmd = $excelConn.CreateCommand()
    $excelCmd.CommandText = "SELECT * FROM [$sheetName`$]"
    $excelReader = $excelCmd.ExecuteReader()

    if (-not $excelReader.HasRows) {
        throw "Excel sheet '$sheetName' has no rows."
    }

    # ==========================
    # VALIDATE EXCEL COLUMNS (case-insensitive)
    # ==========================
    $excelColSet = @{}
    for ($i = 0; $i -lt $excelReader.FieldCount; $i++) {
        $colName = $excelReader.GetName($i)
        if ($colName) {
            $key = $colName.ToLowerInvariant()
            if (-not $excelColSet.ContainsKey($key)) {
                $excelColSet[$key] = $true
            }
        }
    }

    $missing = @()
    foreach ($dc in $destColumns) {
        $key = $dc.ToLowerInvariant()
        if (-not $excelColSet.ContainsKey($key)) {
            $missing += $dc
        }
    }

    if ($missing.Count -gt 0) {
        throw "The following required columns are missing from Excel: $($missing -join ', ')"
    }

    # ==========================
    # OPEN SQL CONNECTION
    # ==========================
    $sqlConn = New-Object System.Data.SqlClient.SqlConnection($sqlConnString)
    $sqlConn.Open()

    # ==========================
    # DELETE EXISTING BY VALN_DATE
    # ==========================
    if ($valnDate -ne $null) {
        $deleteCmd = $sqlConn.CreateCommand()
        $deleteCmd.CommandText = "DELETE FROM $tableName WHERE VALN_DATE = @Val"
        $param = $deleteCmd.Parameters.Add("@Val", [System.Data.SqlDbType]::DateTime)
        $param.Value = $valnDate

        $deletedRows = [int]$deleteCmd.ExecuteNonQuery()
    }

    # ==========================
    # ROW COUNT BEFORE LOAD
    # ==========================
    $countBeforeCmd = $sqlConn.CreateCommand()
    $countBeforeCmd.CommandText = "SELECT COUNT(*) FROM $tableName"
    $rowsBefore = [int]$countBeforeCmd.ExecuteScalar()

    # ==========================
    # BULK COPY
    # ==========================
    $bulkOptions = [System.Data.SqlClient.SqlBulkCopyOptions]::TableLock
    $bulkCopy = New-Object System.Data.SqlClient.SqlBulkCopy($sqlConn, $bulkOptions, $null)

    $bulkCopy.DestinationTableName = $tableName
    $bulkCopy.BatchSize       = 20000
    $bulkCopy.BulkCopyTimeout = 0

    foreach ($col in $destColumns) {
        $bulkCopy.ColumnMappings.Add($col, $col) | Out-Null
    }

    $bulkCopy.WriteToServer($excelReader)

    # ==========================
    # ROW COUNT AFTER LOAD
    # ==========================
    $countAfterCmd = $sqlConn.CreateCommand()
    $countAfterCmd.CommandText = "SELECT COUNT(*) FROM $tableName"
    $rowsAfter = [int]$countAfterCmd.ExecuteScalar()

    $insertedRows = $rowsAfter - $rowsBefore
    if ($insertedRows -lt 0) {
        $insertedRows = 0
    }

    $status = "SUCCESS"
}
catch {
    $status = "FAILED: $($_.Exception.Message)"
}
finally {
    if ($excelReader) { try { $excelReader.Close() } catch {} }
    if ($excelCmd)    { try { $excelCmd.Dispose() } catch {} }
    if ($excelConn)   { try { $excelConn.Close() } catch {} }
    if ($bulkCopy)    { try { $bulkCopy.Close() } catch {} ; try { $bulkCopy.Dispose() } catch {} }
    if ($sqlConn)     { try { $sqlConn.Close() } catch {} }

    # ==========================
    # WRITE FINAL LOG FILE
    # ==========================
    $log = @(
        "RBC POS Load Summary"
        "------------------------"
        "Timestamp      : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
        "Excel file     : $excelFile"
        "Status         : $status"
        ""
        "VALN_DATE      : $valnDate"
        "Deleted rows   : $deletedRows"
        "Inserted rows  : $insertedRows"
    )

    $log | Out-File -FilePath $logFile -Encoding UTF8

    # ==========================
    # DISPLAY SUMMARY ON SCREEN
    # ==========================
    Write-Host ""
    # Write-Host "============================================="
    Write-Host "  RBC POS VALUATION IMPORT SUMMARY"
    # Write-Host "============================================="
    # Write-Host " VALN_DATE       : $valnDate"
    # Write-Host " Deleted rows    : $deletedRows"
    # Write-Host " Inserted rows   : $insertedRows"
    # Write-Host " Status          : $status"
    # Write-Host " Log file        : $logFile"
   

    # For any external caller that only cares about inserted count:
    Write-Host "Records inserted for Valuations: $insertedRows"
    # Write-Host "============================================="
    Write-Host ""
}
