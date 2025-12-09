# Paths
$tempCsv = "C:\Users\Krish\Documents\DevDocuments\Projects\TradeBlotter\PowerShellScript\IB\F11661553.Activity.20250818.20250818.csv"
$outputXlsx = "C:\Users\Krish\Documents\DevDocuments\Projects\TradeBlotter\PowerShellScript\IB\IB_Activity_Table.xlsx"

# SQL Connection Info
$sqlServer = "(localdb)\MSSQLLocalDB"
$database  = "Blotter"
$schema    = "staging"   # schema where staging tables go

$exportExcel = $true  # Set to $false to skip Excel export for speed
$batchSize   = 10000  # BulkCopy batch size


# -------------------------------
# Ensure required modules
# -------------------------------
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}
Import-Module ImportExcel -ErrorAction Stop

if (-not (Get-Module -ListAvailable -Name SqlServer)) {
    Install-Module -Name SqlServer -Scope CurrentUser -Force -AllowClobber
}
Import-Module SqlServer -ErrorAction Stop

# -------------------------------
# Read CSV without headers
# -------------------------------
$csvContent = Import-Csv -Path $tempCsv -Header (1..500 | ForEach-Object {"Col$_"}) -Delimiter ','

# -------------------------------
# Initialize
# -------------------------------
$inBlock = $false
$headerRow = $null
$bosRow = $null
$skipNextAsHeader = $false
$sheetName = ""
$headers = @()
$dtDict = @{}          # Store DataTables for each sheet
$excelDict = @{}       # Optional Excel objects

Add-Type -AssemblyName "System.Data"
$now = Get-Date

# -------------------------------
# Parse CSV and populate DataTables directly
# -------------------------------
foreach ($row in $csvContent) {

    # Skip until BOS
    if (-not $inBlock -and $row.Col1 -ne 'BOS') { continue }

    if ($row.Col1 -eq 'BOS') {
        $inBlock = $true
        $bosRow = $row
        $skipNextAsHeader = $true
        continue
    }

    if ($skipNextAsHeader) {
        $headerRow = $row
        $skipNextAsHeader = $false

        $realColumns = @()
        $columnCount = ($headerRow | Get-Member -MemberType NoteProperty).Count
        for ($i = 1; $i -le $columnCount; $i++) {
            $colValue = $headerRow."Col$i"
            if ([string]::IsNullOrWhiteSpace($colValue)) { break }
            $realColumns += $colValue
        }

        # Ensure unique headers
        $uniqueHeaders = @()
        $existing = @{}
        foreach ($h in $realColumns) {
            $colName = $h
            $count = 1
            while ($existing.ContainsKey($colName)) {
                $colName = "$h$count"
                $count++
            }
            $existing[$colName] = $true
            $uniqueHeaders += $colName
        }
        $headers = $uniqueHeaders

        # Determine sheet name
        $sheetName = $bosRow.Col3
        if ([string]::IsNullOrWhiteSpace($sheetName)) { $sheetName = "Block$($dtDict.Count + 1)" }
        $sheetName = $sheetName -replace '[\\\/\*\[\]\:\?\;\,]', ''

        # Create DataTable if not exists
        if (-not $dtDict.ContainsKey($sheetName)) {
            $dt = New-Object System.Data.DataTable
            foreach ($h in $headers) { $dt.Columns.Add($h, [string]) | Out-Null }
            $dt.Columns.Add("LoadDate", [datetime]) | Out-Null
            $dtDict[$sheetName] = $dt
            $excelDict[$sheetName] = @()  # Optional Excel array
        }
        continue
    }

    if ($row.Col1 -eq 'EOS' -and $inBlock) {
        # End of block
        $inBlock = $false
        $bosRow = $null
        $headerRow = $null
        $headers = @()
        continue
    }

    # Add row to DataTable
    if ($inBlock) {
        $dt = $dtDict[$sheetName]
        $dr = $dt.NewRow()
        for ($i = 0; $i -lt ($dt.Columns.Count - 1); $i++) {
            $value = if ($i -lt ($row | Get-Member -MemberType NoteProperty).Count) { $row."Col$($i+1)" } else { [DBNull]::Value }
            $dr[$i] = $value
        }
        $dr["LoadDate"] = $now
        $dt.Rows.Add($dr)

        # Optional Excel
        if ($exportExcel) {
            $obj = [PSCustomObject]@{}
            for ($i = 0; $i -lt ($dt.Columns.Count - 1); $i++) {
                $obj | Add-Member -MemberType NoteProperty -Name $dt.Columns[$i].ColumnName -Value $dr[$i]
            }
            $excelDict[$sheetName] += $obj
        }
    }
}

# -------------------------------
# Export Excel and Bulk Load
# -------------------------------
foreach ($sheetName in $dtDict.Keys) {
    $dt = $dtDict[$sheetName]
    $tableName = "${schema}.[${sheetName}_stg]"

    # Optional Excel export
    if ($exportExcel -and $excelDict.ContainsKey($sheetName)) {
        $appendFlag = Test-Path $outputXlsx
        $excelDict[$sheetName] | Export-Excel -Path $outputXlsx -WorksheetName $sheetName -AutoSize -Append:$appendFlag
    }

    # Check if table exists, create only if missing
    $tableExistsQuery = "SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA='$schema' AND TABLE_NAME='${sheetName}_stg'"
    $tableExists = Invoke-Sqlcmd -ServerInstance $sqlServer -Database $database -Query $tableExistsQuery -TrustServerCertificate

    if (-not $tableExists) {
        # Create table
        $colDefs = $dt.Columns | ForEach-Object { "[$($_.ColumnName)] NVARCHAR(MAX)" }
        $colDefs += "[LoadDate] DATETIME"
        $createQuery = "CREATE TABLE $tableName (" + ($colDefs -join ", ") + ");"
        Invoke-Sqlcmd -ServerInstance $sqlServer -Database $database -Query $createQuery -TrustServerCertificate
    }

    # Bulk insert
    $connStr = "Server=$sqlServer;Database=$database;Integrated Security=True;"
    $bulkCopy = New-Object Data.SqlClient.SqlBulkCopy($connStr)
    $bulkCopy.DestinationTableName = $tableName
    $bulkCopy.BatchSize = $batchSize
    $bulkCopy.WriteToServer($dt)
    $bulkCopy.Close()
}

Write-Host "Process completed: SQL staging tables loaded and Excel exported (if enabled)."
