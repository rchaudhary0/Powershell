# ==============================
# Script: Load_RBC_POS_Staging.ps1
# Purpose: Load Excel data from sheet 'VALXL_SOM-99' into SQL Server table RBC_POS_Staging
# ==============================

# ----- CONFIGURATION -----
#$excelFile = "C:\psscript\RBC\SOM-99_VALXL_20250520.xlsx"   # <-- change this to actual file path
param (
    [string]$excelFile = "C:\psscript\RBC\SOM-99_VALXL_20250520.xlsx"
)

# Validate input
if (-not (Test-Path $excelFile)) {
    Write-Host "ERROR: excel file not found at path: $excelFile"
    exit 1
}

$sheetName = "VALXL_SOM-99"
$serverName = "Localhost"                 # <-- e.g. SERVER01\SQLEXPRESS
$databaseName = "TradeBlotter_V2"                 # <-- e.g. RBC_Reporting
$tableName = "src.POS_RBC_Staging"
$user = "Ezo_dbuser"
$password = "Ezo098761234511"

# ----- LOAD EXCEL MODULE -----
# If not installed, install ImportExcel module (no Excel required)
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Force -Scope CurrentUser
}
Import-Module ImportExcel

# ----- READ EXCEL DATA -----
Write-Host "Reading data from Excel sheet '$sheetName'..."
$data = Import-Excel -Path $excelFile -WorksheetName $sheetName

if ($data.Count -eq 0) {
    Write-Error "No data found in Excel sheet '$sheetName'. Exiting."
    exit 1
}

# ----- ADD UpdatedOn COLUMN -----
$currentTime = Get-Date
$data | ForEach-Object { $_ | Add-Member -NotePropertyName "UpdatedOn" -NotePropertyValue $currentTime }

# ----- BULK INSERT TO SQL SERVER -----
Write-Host "Preparing SQL bulk copy..."

# Convert to DataTable for SqlBulkCopy
function ConvertTo-DataTable {
    param([System.Collections.IEnumerable]$Data)

    $dataTable = New-Object System.Data.DataTable

    foreach ($prop in ($Data | Get-Member -MemberType NoteProperty | Select-Object -ExpandProperty Name)) {
        [void]$dataTable.Columns.Add($prop)
    }

    foreach ($item in $Data) {
        $row = $dataTable.NewRow()
        foreach ($prop in $dataTable.Columns.ColumnName) {
            $row[$prop] = $item.$prop
        }
        $dataTable.Rows.Add($row)
    }

    return ,$dataTable
}

$dataTable = ConvertTo-DataTable -Data $data

# SQL Connection String
$connectionString = "Server=$serverName;Database=$databaseName;User ID=$user;Password=$password;"

# Bulk copy to SQL
$bulkCopy = New-Object Data.SqlClient.SqlBulkCopy($connectionString, [System.Data.SqlClient.SqlBulkCopyOptions]::KeepIdentity)
$bulkCopy.DestinationTableName = $tableName
$bulkCopy.BatchSize = 5000
$bulkCopy.BulkCopyTimeout = 600

# Map columns automatically (by name)
foreach ($col in $dataTable.Columns) {
    $bulkCopy.ColumnMappings.Add($col.ColumnName, $col.ColumnName) | Out-Null
}

Write-Host "Loading $($dataTable.Rows.Count) rows into [$tableName]..."
$bulkCopy.WriteToServer($dataTable)
Write-Host "Data load completed successfully at $(Get-Date)."