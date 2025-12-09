# === CONFIGURATION ===
#$csvPath    = "C:\psscript\RBC\RBC TRN.csv"

param (
    [string]$csvPath = "C:\psscript\RBC\RBC TRN.csv"
)

# Validate input
if (-not (Test-Path $csvPath)) {
    Write-Host "ERROR: CSV file not found at path: $csvPath"
    exit 1
}

$tableName  = "src.TRN_RBC_Staging"
$server     = "localhost"
$database   = "TradeBlotter_V2"
$user = "Ezo_dbuser"
$password = "Ezo098761234511"

# === SQL CONNECTION ===
$sqlConnection = New-Object System.Data.SqlClient.SqlConnection
$sqlConnection.ConnectionString = "Server=$server;Database=$database;User ID=$user;Password=$password;"
$sqlConnection.Open()

# === READ CSV LINES ===
$lines = Get-Content -Path $csvPath
if ($lines.Count -lt 2) {
    Write-Error "CSV file is empty or missing data rows."
    exit
}

# === PROCESS HEADERS ===
$rawHeaders = $lines[0].Split(',')
$headerCount = @{}
$renamedHeaders = @()

foreach ($header in $rawHeaders) {
    $trimmed = $header.Trim('"')
    if ($headerCount.ContainsKey($trimmed)) {
        $headerCount[$trimmed] += 1
        $newHeader = "${trimmed}_$($headerCount[$trimmed])"
    } else {
        $headerCount[$trimmed] = 0
        $newHeader = $trimmed
    }
    $renamedHeaders += $newHeader
}

# === LOG HEADER MAPPING ===
Write-Host "`n=== Header Mapping ==="
for ($i = 0; $i -lt $rawHeaders.Count; $i++) {
    Write-Host "$($rawHeaders[$i]) → $($renamedHeaders[$i])"
}
Write-Host "======================`n"

# === REBUILD CSV WITH RENAMED HEADERS ===
$tempCsv = "$env:TEMP\deduped.csv"
$lines[0] = ($renamedHeaders -join ',')
$lines | Set-Content -Path $tempCsv

# === IMPORT CLEANED CSV ===
$data = Import-Csv -Path $tempCsv

# === INSERT INTO DATABASE ===
#foreach ($row in $data) {
#    $columns = $renamedHeaders -join ", "
#    $values  = ($renamedHeaders | ForEach-Object { "'$($row.$_)'" }) -join ", "
#    $query   = "INSERT INTO $tableName ($columns) VALUES ($values)"
#
#    $command = $sqlConnection.CreateCommand()
#    $command.CommandText = $query
#    $command.ExecuteNonQuery()
#}

foreach ($row in $data) {
    $escapedColumns = ($renamedHeaders | ForEach-Object { "[{0}]" -f $_ }) -join ", "
    $escapedValues  = ($renamedHeaders | ForEach-Object { "'$($row.$_)'" }) -join ", "
    $query = "INSERT INTO $tableName ($escapedColumns) VALUES ($escapedValues)"

    $command = $sqlConnection.CreateCommand()
    $command.CommandText = $query
    $command.ExecuteNonQuery()
}

# === CLEANUP ===
$sqlConnection.Close()
Remove-Item -Path $tempCsv -Force
Write-Host "`CSV data load complete. Duplicate headers handled with suffixing."

$sqlConnection.Close()
exit