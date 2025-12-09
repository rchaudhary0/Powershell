param (
    [string]$excelPath # = "C:\TradeBlotter\psscript\IB\IB_Activity_Table.xlsx"
)

# ==========================
# Config
# ==========================
# Validate input
if (-not (Test-Path $excelPath)) {
    Write-Host "ERROR: excel file not found at path: $excelPath"
    exit 1
}

# $sheetName   = "Position trade date basis"
$sheetName   = "Position"
$logPath     = "C:\TradeBlotter\psscript\Logs\IB_PositionLoad.log"
$tableName   = "src.POS_IB_Staging"
$server      = "som-esh-uat-0\SQLEXPRESS"
$database    = "TradeBlotter"
$user        = "Som_API"
$password    = "Som_API@2025"

# Column range to import (from column C to last column "Weight")
$startColName = "ClientAccountID"  # column C
$endColName   = "Weight"           # last column to include

# ==========================
# Modules
# ==========================
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}
Import-Module ImportExcel -ErrorAction Stop

# (Optional) SqlServer module for Invoke-Sqlcmd
if (-not (Get-Module -ListAvailable -Name SqlServer)) {
    try {
        Install-Module -Name SqlServer -Scope CurrentUser -Force -ErrorAction SilentlyContinue
    } catch { }
}
Import-Module SqlServer -ErrorAction SilentlyContinue

# ==========================
# Logging
# ==========================
function Write-Log {
    param ([string]$message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $logPath -Value "$timestamp - $message"
}

# ==========================
# Step 1: Read Excel sheet
# ==========================
Write-Log "Reading sheet '$sheetName' from $excelPath"
$data = Import-Excel -Path $excelPath -WorksheetName $sheetName

if (-not $data -or $data.Count -eq 0) {
    Write-Log "No data returned from Excel sheet '$sheetName'. Exiting."
    Write-Host "No data in Excel sheet."
    exit 1
}

# Get all column names from the first row
$allCols = $data[0].psobject.Properties.Name

# Find indices for start and end columns
$startIndex = [array]::IndexOf($allCols, $startColName)
$endIndex   = [array]::IndexOf($allCols, $endColName)

if ($startIndex -lt 0) {
    Write-Host "ERROR: Start column '$startColName' not found in Excel."
    Write-Log "ERROR: Start column '$startColName' not found in Excel."
    exit 1
}
if ($endIndex -lt 0) {
    Write-Host "ERROR: End column '$endColName' not found in Excel."
    Write-Log "ERROR: End column '$endColName' not found in Excel."
    exit 1
}
if ($endIndex -lt $startIndex) {
    Write-Host "ERROR: End column '$endColName' is before start column '$startColName'."
    Write-Log "ERROR: End column '$endColName' is before start column '$startColName'."
    exit 1
}

# Select only the desired columns: ClientAccountID ... weight
$selectedCols = $allCols[$startIndex..$endIndex]
Write-Log "Selected columns: $($selectedCols -join ', ')"

# ==========================
# Step 2: Create DataTable
# ==========================
Add-Type -AssemblyName "System.Data"
$dt = New-Object System.Data.DataTable

# Add selected columns from Excel headers
foreach ($col in $selectedCols) {
    [void]$dt.Columns.Add($col, [string])
}
[void]$dt.Columns.Add("UpdatedOn", [datetime])

# ==========================
# Step 3: Populate DataTable
# ==========================
$now = Get-Date
foreach ($row in $data) {
    $dr = $dt.NewRow()
    foreach ($col in $selectedCols) {
        $dr[$col] = $row.$col
    }
    $dr["UpdatedOn"] = $now
    $dt.Rows.Add($dr)
}

Write-Log "DataTable populated with $($dt.Rows.Count) rows and $($dt.Columns.Count) columns."

# ==========================
# Step 4: Create table if not exists
# ==========================
# Split schema and table name
$schemaName = "dbo"
$tblNameOnly = $tableName

if ($tableName -like "*.*") {
    $parts = $tableName.Split('.', 2)
    $schemaName = $parts[0]
    $tblNameOnly = $parts[1]
}

$tableExistsQuery = @"
SELECT 1
FROM INFORMATION_SCHEMA.TABLES
WHERE TABLE_SCHEMA = '$schemaName'
  AND TABLE_NAME   = '$tblNameOnly'
"@

$tableExists = Invoke-Sqlcmd -ServerInstance $server -Database $database -Query $tableExistsQuery

if (-not $tableExists) {
    $colDefs = $dt.Columns | ForEach-Object {
        if ($_.ColumnName -eq "UpdatedOn") {
            "[UpdatedOn] DATETIME"
        } else {
            "[{0}] NVARCHAR(MAX)" -f $_.ColumnName.Replace("'", "''")
        }
    }
    $createQuery = "CREATE TABLE $tableName (" + ($colDefs -join ", ") + ");"
    Invoke-Sqlcmd -ServerInstance $server -Database $database -Query $createQuery
    Write-Log "Created table $tableName"
} else {
    Write-Log "Table $tableName already exists."
}

# ==========================
# Step 5: Bulk insert
# ==========================
$connStr = "Server=$server;Database=$database;User ID=$user;Password=$password;"

$bulkCopy = New-Object System.Data.SqlClient.SqlBulkCopy($connStr)
$bulkCopy.DestinationTableName = $tableName
$bulkCopy.BatchSize = 10000

# Explicit column mappings – safer if table already exists
foreach ($col in $selectedCols) {
    [void]$bulkCopy.ColumnMappings.Add($col, $col)
}
[void]$bulkCopy.ColumnMappings.Add("UpdatedOn", "UpdatedOn")

$bulkCopy.WriteToServer($dt)
$bulkCopy.Close()

Write-Log "Bulk insert completed for $tableName"
Write-Host "Bulk insert completed for $tableName"
