# =============================
# CONFIGURATION
# =============================
#$csvPath      = "C:\tradeblotter\psscript\Barclays\Balances\20 Aug 2025.csv"
param (
    [string]$csvPath #= "C:\tradeblotter\psscript\Barclays\Balances\20 Aug 2025.csv"
)

# Validate input
if (-not (Test-Path $csvPath)) {
    Write-Host "ERROR: CSV file not found at path: $csvPath"
    exit 1
}
$cleanedPath  = "$($csvPath).cleaned.csv"
$logPath      = "C:\psscript\Logs\BarclaysNetBalance.log"
$tableName    = "src.pos_barc_staging"
# $server    = "som-esh-uat-0\SQLEXPRESS"
# $database  = "TradeBlotter"
# $username  = "Som_API"
# $password  = "Som_API@2025"

$server       = "localhost"
$database     = "TradeBlotter_V2"
$username = "Ezo_dbuser"
$password = "Ezo098761234511"

# Function: Log message
function Write-Log {
    param ([string]$message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $logPath -Value "$timestamp - $message"
}

# Step 1: Read and normalize header
Write-Log "Starting ingestion for $csvPath"
$rawHeader = (Get-Content $csvPath | Select-Object -Skip 1 -First 1).Trim('"').Split(',')
$rawHeader += "UpdatedOn"
$headerLine = ($rawHeader -join ",")

# Step 2: Clean and transform data rows
Write-Log "Cleaning data and preparing load file: $cleanedPath"
$rows = Get-Content $csvPath | Select-Object -Skip 2
$processedRows = @()
$rowIndex = 0

foreach ($line in $rows) {
    $rowIndex++
    $fields = $line.Split(',')

    # Strip quotes from all fields
    $cleanFields = $fields | ForEach-Object {
        $_.Trim('"')
    }

    # Normalize BAL DT (column 7, index 6)
    if ($cleanFields.Count -ge 7) {
        $rawDate = $cleanFields[6]
        if ($rawDate -match '^\d{2}/\d{2}/\d{2}$') {
            try {
                $parsedDate = [datetime]::ParseExact($rawDate, 'dd/MM/yy', $null)
                $cleanFields[6] = $parsedDate.ToString('yyyy-MM-dd')
            } catch {
                Write-Log "Row $rowIndex - Failed to parse BAL DT: '$rawDate'"
                $cleanFields[6] = ''
            }
        }
    }

    # Append UpdatedOn timestamp
    $cleanFields += (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $processedRows += ($cleanFields -join ",")
}

# Step 3: Write cleaned file
# Save cleaned CSV as UTF-8 without BOM
[System.IO.File]::WriteAllLines($cleanedPath, @($headerLine) + $processedRows, [System.Text.Encoding]::UTF8)
Write-Log "Cleaned file written with $($processedRows.Count) rows"

# Step 4: Construct BULK INSERT SQL
$sqlPath = $cleanedPath -replace '\\', '\\\\'
$bulkInsertQuery = @"
BULK INSERT $tableName
FROM '$sqlPath'
WITH (
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIRSTROW = 2,
    CODEPAGE = '65001'
)
"@

# Step 5: Execute SQL
Write-Log "Executing bulk insert into $database.$tableName"
#Invoke-Sqlcmd -Query $bulkInsertQuery -ServerInstance $server -Database $database -TrustServerCertificate
Invoke-Sqlcmd -Query $bulkInsertQuery -ServerInstance $server -Database $database -UserName $username -Password $password
Write-Log "Bulk insert completed for $tableName"

# Optional: Clean up
Remove-Item -Path $cleanedPath -Force
Write-Log "Cleaned file deleted: $cleanedPath"

# Remove-Item $cleanedPath -Force
