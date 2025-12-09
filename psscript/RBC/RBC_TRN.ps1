param (
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$csvPath
)

# =========================
# CONFIGURATION
# =========================

$SchemaName = "src"                  # Schema in SQL
$tableName  = "TRN_RBC_Staging"      # Table name only (no schema here)

$server     = "localhost"
$database   = "TradeBlotter_V2"
$user       = "Ezo_dbuser"
$password   = "Ezo098761234511"



# Build fully-qualified table name: e.g. src.TRN_RBC_Staging
$FullTableName = "$SchemaName.$tableName"

# =========================
# VALIDATE CSV PATH
# =========================

if ([string]::IsNullOrWhiteSpace($csvPath)) {
    Write-Error "CSV path parameter is null or empty. Please pass -csvPath <path-to-csv>."
    exit 1
}

if (-not (Test-Path -Path $csvPath -PathType Leaf)) {
    Write-Error "CSV file not found at: $csvPath"
    exit 1
}

# =========================
# SQL CONNECTION
# =========================

$sqlConnection = New-Object System.Data.SqlClient.SqlConnection
$sqlConnection.ConnectionString = "Server=$server;Database=$database;User ID=$user;Password=$password;"

try {
    $sqlConnection.Open()
}
catch {
    Write-Error "Failed to open SQL connection: $($_.Exception.Message)"
    exit 1
}

# =========================
# READ RAW CSV LINES
# =========================

$lines = Get-Content -Path $csvPath

if (-not $lines -or $lines.Count -lt 2) {
    Write-Error "CSV file is empty or missing data rows: $csvPath"
    $sqlConnection.Close()
    exit 1
}

# =========================
# PROCESS HEADERS (HANDLE DUPLICATES)
# =========================

$rawHeaders     = $lines[0].Split(',')
$headerCount    = @{}
$renamedHeaders = @()

foreach ($header in $rawHeaders) {
    # Remove wrapping quotes from header name if present
    $trimmed = $header.Trim('"')

    if ($headerCount.ContainsKey($trimmed)) {
        $headerCount[$trimmed] += 1
        $newHeader = "${trimmed}_$($headerCount[$trimmed])"
    }
    else {
        $headerCount[$trimmed] = 0
        $newHeader = $trimmed
    }

    $renamedHeaders += $newHeader
}

# =========================
# REBUILD TEMP CSV WITH FIXED HEADERS
# =========================

$tempCsv = Join-Path $env:TEMP "deduped_rbc_trn.csv"

# Replace first line (headers) with renamed headers
$lines[0] = ($renamedHeaders -join ',')

# Write to temp CSV
$lines | Set-Content -Path $tempCsv

# Import cleaned CSV
$data = Import-Csv -Path $tempCsv

if (-not $data -or $data.Count -eq 0) {
    Write-Error "After processing, no data rows were found in the CSV."
    $sqlConnection.Close()
    Remove-Item -Path $tempCsv -Force -ErrorAction SilentlyContinue
    exit 1
}

# =========================
# DELETE EXISTING RECORDS BY [Posted Date]
# =========================

# Collect distinct [Posted Date] values from the CSV (assuming header is exactly 'Posted Date')
$postedDateColumnName = 'Posted Date'

if ($renamedHeaders -contains $postedDateColumnName) {
    $postedDates = $data |
        Where-Object { $_.$postedDateColumnName -and (-not [string]::IsNullOrWhiteSpace($_.$postedDateColumnName)) } |
        Select-Object -ExpandProperty $postedDateColumnName -Unique

    if ($postedDates -and $postedDates.Count -gt 0) {
        # Build IN() list with properly escaped values
        $inClause = ($postedDates | ForEach-Object {
            $val = $_ -replace "'", "''"
            "'$val'"
        }) -join ", "

        $deleteQuery = "DELETE FROM $FullTableName WHERE [Posted Date] IN ($inClause)"

        $deleteCommand = $sqlConnection.CreateCommand()
        $deleteCommand.CommandText = $deleteQuery

        try {
            $rowsDeleted = $deleteCommand.ExecuteNonQuery()
            # Write-Host "Deleted $rowsDeleted existing record(s) from $FullTableName for matching [Posted Date] values from CSV."
        }
        catch {
            Write-Warning "Failed to delete existing records by [Posted Date]: $($_.Exception.Message)"
        }
    }
    else {
        Write-Host "No [Posted Date] values found in CSV to use for deletion."
    }
}
else {
    Write-Warning "Column 'Posted Date' not found in CSV headers. Skipping deletion of existing records."
}

# =========================
# COUNTERS
# =========================

$insertCount = 0
$failedCount = 0

# =========================
# SAFE INSERT LOOP
# =========================

foreach ($row in $data) {

    # Escape column names (wrap in [])
    $escapedColumns = ($renamedHeaders | ForEach-Object { "[{0}]" -f $_ }) -join ", "

    # Escape values (quotes + NULL handling)
    $escapedValues = ($renamedHeaders | ForEach-Object {
        $val = $row.$_

        if ($null -eq $val -or [string]::IsNullOrWhiteSpace($val)) {
            "NULL"
        }
        else {
            # Escape single quotes inside the value for SQL
            $val = $val -replace "'", "''"
            "'$val'"
        }
    }) -join ", "

    # Build SQL INSERT
    $query = "INSERT INTO $FullTableName ($escapedColumns) VALUES ($escapedValues)"

    # Create command
    $command = $sqlConnection.CreateCommand()
    $command.CommandText = $query

    try {
        $command.ExecuteNonQuery() | Out-Null
        $insertCount++
    }
    catch {
        $failedCount++
        # Comment this out if you truly never want to see any error detail:
        Write-Warning "A row failed to insert: $($_.Exception.Message)"
        continue
    }
}

# =========================
# CLEANUP
# =========================

$sqlConnection.Close()
Remove-Item -Path $tempCsv -Force -ErrorAction SilentlyContinue

# =========================
# SUMMARY
# =========================

Write-Host ""
Write-Host "CSV data load complete."
Write-Host "Records inserted for Transactions: $insertCount"
Write-Host "Failed rows     : $failedCount"
Write-Host ""
