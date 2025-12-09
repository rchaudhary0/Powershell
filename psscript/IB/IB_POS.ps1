param (
    [string]$excelPath # e.g. "C:\TradeBlotter\psscript\IB\IB_Activity_Table.xlsx"
)

# ==========================
# Config
# ==========================
if (-not (Test-Path $excelPath)) {
    Write-Host "ERROR: excel file not found at path: $excelPath"
    exit 1
}

# $sheetName   = "Position trade date basis"
$sheetName   = "Position"
$logPath     = "C:\TradeBlotter\psscript\Logs\IB_PositionLoad.log"
$tableName   = "src.POS_IB_Staging"
$server      = "localhost"
$database    = "TradeBlotter_V2"
$user        = "Ezo_dbuser"
$password    = "Ezo098761234511"


# Column range to import into staging (from column C to last column "Weight")
$startColName = "ClientAccountID"  # column C
$endColName   = "Weight"           # last column to include

# Single connection string used by delete + bulk insert
$connStr = "Server=$server;Database=$database;User ID=$user;Password=$password;"

# ==========================
# Logging
# ==========================
function Write-Log {
    param ([string]$message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $logPath -Value "$timestamp - $message"
}

# ==========================
# Modules
# ==========================
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}
Import-Module ImportExcel -ErrorAction Stop

Add-Type -AssemblyName "System.Data"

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

# All Excel columns (for deletion logic & column range)
$allCols = $data[0].psobject.Properties.Name
Write-Log "All Excel columns: $($allCols -join ', ')"

# ==========================
# Step 2: Determine staging columns
# ==========================
$startIndex = [array]::IndexOf($allCols, $startColName)
$endIndex   = [array]::IndexOf($allCols, $endColName)

if ($startIndex -lt 0) {
    Write-Host "ERROR: Start column '$startColName' not found in Excel."
    Write-Log  "ERROR: Start column '$startColName' not found in Excel."
    exit 1
}
if ($endIndex -lt 0) {
    Write-Host "ERROR: End column '$endColName' not found in Excel."
    Write-Log  "ERROR: End column '$endColName' not found in Excel."
    exit 1
}
if ($endIndex -lt $startIndex) {
    Write-Host "ERROR: End column '$endColName' is before start column '$startColName'."
    Write-Log  "ERROR: End column '$endColName' is before start column '$startColName'."
    exit 1
}

# Columns to actually push into src.POS_IB_Staging
$selectedCols = $allCols[$startIndex..$endIndex]
Write-Log "Selected columns for staging: $($selectedCols -join ', ')"

# ==========================
# Step 3: Create & populate DataTable
# ==========================
$dt = New-Object System.Data.DataTable

foreach ($col in $selectedCols) {
    [void]$dt.Columns.Add($col, [string])
}
[void]$dt.Columns.Add("UpdatedOn", [datetime])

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

# =======================================================
# Step 4: Delete existing records for dates in this file
# =======================================================
$dateColName = 'ReportDate'

# Use full Excel columns (ReportDate might be outside staging range)
$dataCols = $data[0].psobject.Properties.Name
if ($dataCols -notcontains $dateColName) {
    Write-Log "Date column '$dateColName' not found in Excel data; skipping delete of existing records."
}
else {
    Write-Log "Using date column '$dateColName' from Excel data for delete-before-insert logic."

    # Collect and normalise distinct dates from Excel as yyyy-MM-dd
    $dateValues = @()

    foreach ($row in $data) {
        $val = $row.$dateColName

        if ($null -eq $val) { continue }
        if ($val -is [string] -and $val.Trim() -eq '') { continue }

        try {
            if ($val -is [double] -or $val -is [int]) {
                # Excel serial number
                $parsed = [datetime]::FromOADate([double]$val)
            } else {
                # String or DateTime
                $parsed = [datetime]$val
            }

            $dateValues += $parsed.Date.ToString('yyyy-MM-dd')
        }
        catch {
            Write-Log "Could not parse value '$val' in column '$dateColName' as date; skipping."
        }
    }

    $distinctDates = $dateValues | Sort-Object -Unique

    if ($distinctDates -and $distinctDates.Count -gt 0) {
        Write-Log "Distinct ReportDate values from Excel: $($distinctDates -join ', ')"

        # Build an IN ('2025-11-07','2025-11-08',...) list
        $dateLiterals = $distinctDates | ForEach-Object { "'" + $_ + "'" }
        $dateList     = $dateLiterals -join ","

        # Build the *exact* SQL you said works in SSMS
        $deleteSql = @"
DELETE FROM $tableName
WHERE LTRIM(RTRIM([ReportDate])) IN ($dateList);
"@

        Write-Log "Delete SQL to execute: $deleteSql"

        # Also count rows before/after to see effect
        $countSql = @"
SELECT COUNT(*) AS Cnt
FROM $tableName
WHERE LTRIM(RTRIM([ReportDate])) IN ($dateList);
"@

        $conn = New-Object System.Data.SqlClient.SqlConnection($connStr)
        $conn.Open()

        # Count before
        $countCmdBefore = $conn.CreateCommand()
        $countCmdBefore.CommandText = $countSql
        $rowsBefore = $countCmdBefore.ExecuteScalar()
        Write-Log "Rows matching ReportDate (trimmed) before delete: $rowsBefore"

        # Run delete
        $delCmd = $conn.CreateCommand()
        $delCmd.CommandText = $deleteSql
        $rowsDeleted = $delCmd.ExecuteNonQuery()
        Write-Log "Rows deleted by delete statement: $rowsDeleted"

        # Count after
        $countCmdAfter = $conn.CreateCommand()
        $countCmdAfter.CommandText = $countSql
        $rowsAfter = $countCmdAfter.ExecuteScalar()
        Write-Log "Rows matching ReportDate (trimmed) after delete: $rowsAfter"

        $conn.Close()
    }
    else {
        Write-Log "No valid date values detected in column '$dateColName'; skipping delete of existing records."
    }
}

# ==========================
# Step 5: Bulk insert
# ==========================
$bulkCopy = New-Object System.Data.SqlClient.SqlBulkCopy($connStr)
$bulkCopy.DestinationTableName = $tableName
$bulkCopy.BatchSize = 10000

foreach ($col in $selectedCols) {
    [void]$bulkCopy.ColumnMappings.Add($col, $col)
}
[void]$bulkCopy.ColumnMappings.Add("UpdatedOn", "UpdatedOn")

$bulkCopy.WriteToServer($dt)
$bulkCopy.Close()

Write-Log "Bulk insert completed for $tableName"
Write-Host "Bulk insert completed for $tableName"
