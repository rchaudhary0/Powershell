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

$sheetName   = "Trades"
$logPath     = "C:\TradeBlotter\psscript\Logs\IB_TRN_Load.log"
$tableName   = "src.TRN_IB_Staging"
$server      = "som-esh-uat-0\SQLEXPRESS"
$database    = "TradeBlotter"
$user        = "Som_API"
$password    = "Som_API@2025"

# Column range to import
$startColName = "ClientAccountID"  # column C
$endColName   = "Weight"           # last column to include

# ==========================
# Modules
# ==========================
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}
Import-Module ImportExcel -ErrorAction Stop

if (-not (Get-Module -ListAvailable -Name SqlServer)) {
    try { Install-Module -Name SqlServer -Scope CurrentUser -Force -ErrorAction SilentlyContinue } catch {}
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

# --- HANDLE EMPTY SHEET ---
if (-not $data -or $data.Count -eq 0) {
    Write-Log "Sheet '$sheetName' contains NO RECORDS. Nothing to load."
    Write-Host "No data found in sheet '$sheetName'. Process completed with no load."
    return   # ← DO NOT EXIT AS ERROR
}

# Get all column names from the first row
$allCols = $data[0].psobject.Properties.Name

# Find indices for start and end columns
$startIndex = [array]::IndexOf($allCols, $startColName)
$endIndex   = [array]::IndexOf($allCols, $endColName)

if ($startIndex -lt 0) {
    Write-Log "ERROR: Start column '$startColName' not found."
    Write-Host "ERROR: Start column '$startColName' not found."
    return
}
if ($endIndex -lt 0) {
    Write-Log "ERROR: End column '$endColName' not found."
    Write-Host "ERROR: End column '$endColName' not found."
    return
}
if ($endIndex -lt $startIndex) {
    Write-Log "ERROR: End column '$endColName' is before start column '$startColName'."
    Write-Host "ERROR: End column '$endColName' is before start column '$startColName'."
    return
}

# Select desired columns
$selectedCols = $allCols[$startIndex..$endIndex]
Write-Log "Selected columns: $($selectedCols -join ', ')"

# ==========================
# Step 2: Create DataTable
# ==========================
Add-Type -AssemblyName "System.Data"
$dt = New-Object System.Data.DataTable

foreach ($col in $selectedCols) { [void]$dt.Columns.Add($col, [string]) }
[void]$dt.Columns.Add("UpdatedOn", [datetime])

# ==========================
# Step 3: Populate DataTable
# ==========================
$now = Get-Date

foreach ($row in $data) {
    $dr = $dt.NewRow()
    foreach ($col in $selectedCols) { $dr[$col] = $row.$col }
    $dr["UpdatedOn"] = $now
    $dt.Rows.Add($dr)
}

Write-Log "DataTable populated with $($dt.Rows.Count) rows."

# If rows = 0 after filtering, do not insert
if ($dt.Rows.Count -eq 0) {
    Write-Log "Filtered dataset returned ZERO ROWS. No insert performed."
    Write-Host "No rows to insert. Process complete."
    return
}

# ==========================
# Step 4: Create table if not exists
# ==========================
$schemaName = "src"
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
AND TABLE_NAME = '$tblNameOnly'
"@

$tableExists = Invoke-Sqlcmd -ServerInstance $server -Database $database -
