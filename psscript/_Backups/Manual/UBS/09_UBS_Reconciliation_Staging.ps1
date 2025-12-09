# Configuration
$excelPath   = "C:\TradeBlotter\psscript\UBS\Reconciliation.xlsx"
$sheetName   = "Account number"
$logPath     = "C:\TradeBlotter\psscript\Logs\UBS_RECON.log"
$tableName   = "src.UBS_Reconciliation_Staging"
$server      = "som-esh-uat-0\SQLEXPRESS"
$database    = "TradeBlotter"

# Load required module
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}
Import-Module ImportExcel -ErrorAction Stop

# Function: Log message
function Write-Log {
    param ([string]$message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $logPath -Value "$timestamp - $message"
}

# Step 1: Read Excel sheet
Write-Log "Reading sheet '$sheetName' from $excelPath"
$data = Import-Excel -Path $excelPath -WorksheetName $sheetName

# Step 2: Create DataTable
Add-Type -AssemblyName "System.Data"
$dt = New-Object System.Data.DataTable

# Add columns from Excel headers
foreach ($col in $data[0].psobject.Properties.Name) {
    $dt.Columns.Add($col, [string]) | Out-Null
}
$dt.Columns.Add("UpdatedOn", [datetime]) | Out-Null

# Step 3: Populate DataTable
$now = Get-Date
foreach ($row in $data) {
    $dr = $dt.NewRow()
    foreach ($col in $data[0].psobject.Properties.Name) {
        $dr[$col] = $row.$col
    }
    $dr["UpdatedOn"] = $now
    $dt.Rows.Add($dr)
}

# Step 4: Create table if not exists
$tableExistsQuery = "SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'POS_IB_Staging'"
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
}

# Step 5: Bulk insert
$connStr = "Server=$server;Database=$database;Integrated Security=True;"
$bulkCopy = New-Object Data.SqlClient.SqlBulkCopy($connStr)
$bulkCopy.DestinationTableName = $tableName
$bulkCopy.BatchSize = 10000
$bulkCopy.WriteToServer($dt)
$bulkCopy.Close()

Write-Log "Bulk insert completed for $tableName"