# Configuration
#$csvPath     = "C:\TradeBlotter\psscript\UBS\2025-10-15 SEC_POSITION.csv"
param (
    [string]$csvPath #= "C:\TradeBlotter\psscript\UBS\2025-10-15 SEC_POSITION.csv"
)

# Validate input
if (-not (Test-Path $csvPath)) {
    Write-Host "ERROR: CSV file not found at path: $csvPath"
    exit 1
}
$logPath     = "C:\psscript\Logs\UBS_POS.log"
$tableName   = "src.pos_ubs_staging"
# $server      = "som-esh-uat-0\SQLEXPRESS"
# $database    = "TradeBlotter"
# $user = "Som_API"
# $password = "Som_API@2025"
$server      = "localhost"
$database    = "TradeBlotter_V2"
$user = "Ezo_dbuser"
$password = "Ezo098761234511"
# Function: Log message
function Write-Log {
    param ([string]$message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $logPath -Value "$timestamp - $message"
}

# Step 1: Read CSV
Write-Log "Reading CSV from $csvPath"
$data = Import-Csv -Path $csvPath

# Step 2: Create DataTable
Add-Type -AssemblyName "System.Data"
$dt = New-Object System.Data.DataTable

# Add columns from CSV headers
foreach ($col in $data[0].psobject.Properties.Name) {
    $dt.Columns.Add($col, [string]) | Out-Null
}

# Step 3: Populate DataTable
foreach ($row in $data) {
    $dr = $dt.NewRow()
    foreach ($col in $data[0].psobject.Properties.Name) {
        $dr[$col] = $row.$col
    }
    $dt.Rows.Add($dr)
}

# Step 4: Bulk insert into SQL Server
$connStr = "Server=$server;Database=$database;User ID=$user;Password=$password;"
$bulkCopy = New-Object Data.SqlClient.SqlBulkCopy($connStr)
$bulkCopy.DestinationTableName = $tableName
$bulkCopy.BatchSize = 10000

# Map columns explicitly (optional)
foreach ($col in $dt.Columns) {
    $bulkCopy.ColumnMappings.Add($col.ColumnName, $col.ColumnName) | Out-Null
}

# Execute bulk insert
Write-Log "Executing bulk insert into $tableName"
$bulkCopy.WriteToServer($dt)
$bulkCopy.Close()
Write-Log "Bulk insert completed for $tableName"
