# ==============================
# Script: RBC_POS.ps1
# Purpose: High-performance load of Excel sheet 'VALXL_SOM-99'
#          into SQL table src.POS_RBC_Staging
# ==============================

param (
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$excelFile
)

# ----- CONFIG -----
$sheetName    = "VALXL_SOM-99"
# $serverName   = "som-esh-uat-0\SQLEXPRESS"
# $databaseName = "TradeBlotter"
$tableName    = "src.POS_RBC_Staging"   # schema.table
# $user         = "Som_API"
# $password     = "Som_API@2025"
$serverName     = "localhost"
$databaseName   = "TradeBlotter_V2"
$user = "Ezo_dbuser"
$password = "Ezo098761234511"

# Destination column list in SQL table (excluding UpdatedOn, handled by SQL default)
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

# ----- BASIC VALIDATION -----
if (-not (Test-Path -Path $excelFile)) {
    Write-Error "Excel file not found: $excelFile"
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
        Write-Error "Unsupported file extension '$extension'. Only .xls, .xlsx, .xlsm, .xltx, .xltm are supported."
        exit 1
    }
}

# ----- PREPARE CONNECTION STRINGS -----
$excelConnString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$excelFile;Extended Properties='$extendedProps'"
$sqlConnString   = "Server=$serverName;Database=$databaseName;User ID=$user;Password=$password;"

# Split schema.table
$schemaName    = "src"
$baseTableName = $tableName
if ($tableName -like "*.*") {
    $parts        = $tableName.Split('.', 2)
    $schemaName    = $parts[0]
    $baseTableName = $parts[1]
}

# For COUNT(*)
$fullTableNameForSelect = "[${schemaName}].[${baseTableName}]"

# ----- .NET TYPES -----
Add-Type -AssemblyName "System.Data"

# ----- OBJECT HOLDERS FOR CLEANUP -----
$excelConn   = $null
$excelCmd    = $null
$excelReader = $null
$sqlConn     = $null
$bulkCopy    = $null

try {
    # =============================
    # 1) OPEN EXCEL AS DATA READER
    # =============================
    $excelConn = New-Object System.Data.OleDb.OleDbConnection($excelConnString)
    if (-not $excelConn) { throw "Failed to create OleDbConnection for Excel." }

    $excelCmd = $excelConn.CreateCommand()
    $excelCmd.CommandText = "SELECT * FROM [$sheetName`$]"

    $excelConn.Open()
    $excelReader = $excelCmd.ExecuteReader()
    if (-not $excelReader) {
        throw "Failed to create OleDbDataReader from Excel."
    }

    if (-not $excelReader.HasRows) {
        throw "No data returned from sheet '$sheetName'. Check the sheet name/spelling and that it has data."
    }

    # =============================
    # 2) VALIDATE EXCEL COLUMNS
    # =============================
    $excelColSet = @{}
    for ($i = 0; $i -lt $excelReader.FieldCount; $i++) {
        $colName = $excelReader.GetName($i)
        if ([string]::IsNullOrWhiteSpace($colName)) {
            continue
        }
        $excelColSet[$colName.ToLowerInvariant()] = $true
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

    # Write-Host "Validated Excel columns. Starting bulk copy from file '$excelFile' into [$schemaName.$baseTableName]..."

    # =============================
    # 3) SET UP SQL BULK COPY
    # =============================
    $sqlConn = New-Object System.Data.SqlClient.SqlConnection($sqlConnString)
    if (-not $sqlConn) { throw "Failed to create SqlConnection." }

    $sqlConn.Open()

    # Get row count BEFORE load
    $rowsBefore = 0
    try {
        $countBeforeCmd = $sqlConn.CreateCommand()
        $countBeforeCmd.CommandText = "SELECT COUNT(*) FROM $fullTableNameForSelect"
        $rowsBefore = [int]$countBeforeCmd.ExecuteScalar()
    }
    catch {
        Write-Warning "Could not determine existing row count before load: $($_.Exception.Message)"
        $rowsBefore = 0
    }

    $bulkOptions = [System.Data.SqlClient.SqlBulkCopyOptions]::TableLock -bor `
                   [System.Data.SqlClient.SqlBulkCopyOptions]::KeepIdentity

    $bulkCopy = New-Object System.Data.SqlClient.SqlBulkCopy($sqlConn, $bulkOptions, $null)
    if (-not $bulkCopy) { throw "Failed to create SqlBulkCopy." }

    $bulkCopy.DestinationTableName = "$schemaName.$baseTableName"
    $bulkCopy.BatchSize       = 20000   # tune as needed
    $bulkCopy.BulkCopyTimeout = 0       # infinite timeout for large loads

    foreach ($dc in $destColumns) {
        $bulkCopy.ColumnMappings.Add($dc, $dc) | Out-Null
    }

    if ($bulkCopy.ColumnMappings.Count -eq 0) {
        throw "No column mappings created. Check destColumns and Excel headers."
    }

    # =============================
    # 4) EXECUTE BULK COPY
    # =============================
    $bulkCopy.WriteToServer($excelReader)

    # Get row count AFTER load
    $rowsAfter   = $rowsBefore
    $rowsInserted = 0
    try {
        $countAfterCmd = $sqlConn.CreateCommand()
        $countAfterCmd.CommandText = "SELECT COUNT(*) FROM $fullTableNameForSelect"
        $rowsAfter = [int]$countAfterCmd.ExecuteScalar()
        $rowsInserted = $rowsAfter - $rowsBefore
        if ($rowsInserted -lt 0) { $rowsInserted = 0 }
    }
    catch {
        Write-Warning "Could not determine row count after load: $($_.Exception.Message)"
    }

    # Write-Host ("Bulk load into [{0}.{1}] completed successfully at {2}." -f $schemaName, $baseTableName, (Get-Date))
    Write-Host ("Records inserted for Valuations: {0}" -f $rowsInserted)
}
catch {
    Write-Error "Bulk load failed. Details: $($_.Exception.Message)"
    exit 1
}
finally {
    if ($excelReader -ne $null) {
        try { $excelReader.Close() } catch {}
    }
    if ($excelCmd -ne $null) {
        try { $excelCmd.Dispose() } catch {}
    }
    if ($excelConn -ne $null) {
        try {
            if ($excelConn.State -eq 'Open') { $excelConn.Close() }
            $excelConn.Dispose()
        } catch {}
    }

    if ($bulkCopy -ne $null) {
        try { $bulkCopy.Close() } catch {}
        try { $bulkCopy.Dispose() } catch {}
    }
    if ($sqlConn -ne $null) {
        try {
            if ($sqlConn.State -eq 'Open') { $sqlConn.Close() }
        } catch {}
    }
}
