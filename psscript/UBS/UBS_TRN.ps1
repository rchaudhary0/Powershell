# UBS_TRN.ps1

param (
    [Parameter(Mandatory = $true)]
    [string]$csvPath
)

# Configuration
$logPath   = "C:\TradeBlotter\psscript\Logs\UBS_TRN.log"
$tableName = "src.trn_ubs_staging"

$server   = "localhost"
$database = "TradeBlotter_V2"
$user     = "Ezo_dbuser"
$password = "Ezo098761234511"



function Write-Log {
    param (
        [string]$message
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "$timestamp - $message"
    $line | Tee-Object -FilePath $logPath -Append
}

# Validate input
if (-not (Test-Path $csvPath)) {
    Write-Log "ERROR: CSV file not found at path: $csvPath"
    Write-Host "ERROR: CSV file not found at path: $csvPath"
    exit 1
}

try {
    Write-Log "------------------------------------------------------------"
    # Write-Log "Starting UBS_TRN load for file: $csvPath"

    ###########################################################################
    # Step 1: Load CSV
    ###########################################################################
    Write-Log "Loading CSV data from $csvPath"
    $rows = Import-Csv -Path $csvPath

    if (-not $rows -or $rows.Count -eq 0) {
        throw "No data rows found in CSV."
    }

    ###########################################################################
    # Step 2: Build DataTable from CSV
    ###########################################################################
    # Write-Log "Building DataTable from CSV rows"

    $dt = New-Object System.Data.DataTable

    # Create columns based on CSV header
    $firstRow = $rows[0]
    foreach ($prop in $firstRow.PSObject.Properties.Name) {
        [void]$dt.Columns.Add($prop)
    }

    # Fill DataTable
    foreach ($row in $rows) {
        $dr = $dt.NewRow()
        foreach ($col in $dt.Columns) {
            $colName = $col.ColumnName
            $dr[$colName] = $row.$colName
        }
        [void]$dt.Rows.Add($dr)
    }

    Write-Log "Loaded $($dt.Rows.Count) rows into UBS Security Transaction"

    ###########################################################################
    # Step 3: Build SQL connection string
    ###########################################################################
    $connStr = "Server=$server;Database=$database;User ID=$user;Password=$password;"

    ###########################################################################
    # Step 4: Delete existing rows based on composite key
    #         PTFL_ID, SETTLE_CASH_ACCT_ID, SECURITY_ID,
    #         REPORTING_TRANSACTION_NUMBER, TRADE_CCY, TRADE_DATE
    ###########################################################################
    # Write-Log "Deleting existing rows in $tableName that match incoming file keys"

    # Build distinct list of key combinations from the data table
    $keyView = New-Object System.Data.DataView($dt)
    $distinctKeys = $keyView.ToTable($true,
        "PTFL_ID",
        "SETTLE_CASH_ACCT_ID",
        "SECURITY_ID",
        "REPORTING_TRANSACTION_NUMBER",
        "TRADE_CCY",
        "TRADE_DATE"
    )

    # Write-Log ("Distinct key combinations found: {0}" -f $distinctKeys.Rows.Count)

    $connection = New-Object System.Data.SqlClient.SqlConnection($connStr)
    $connection.Open()

    $deleteCmd = $connection.CreateCommand()
    $deleteCmd.CommandText = @"
DELETE FROM $tableName
WHERE PTFL_ID = @PTFL_ID
  AND SETTLE_CASH_ACCT_ID = @SETTLE_CASH_ACCT_ID
  AND SECURITY_ID = @SECURITY_ID
  AND REPORTING_TRANSACTION_NUMBER = @REPORTING_TRANSACTION_NUMBER
  AND TRADE_CCY = @TRADE_CCY
  AND TRADE_DATE = @TRADE_DATE
"@

    foreach ($keyRow in $distinctKeys.Rows) {
        $deleteCmd.Parameters.Clear() | Out-Null

        $null = $deleteCmd.Parameters.AddWithValue("@PTFL_ID",                     $keyRow["PTFL_ID"])
        $null = $deleteCmd.Parameters.AddWithValue("@SETTLE_CASH_ACCT_ID",         $keyRow["SETTLE_CASH_ACCT_ID"])
        $null = $deleteCmd.Parameters.AddWithValue("@SECURITY_ID",                 $keyRow["SECURITY_ID"])
        $null = $deleteCmd.Parameters.AddWithValue("@REPORTING_TRANSACTION_NUMBER",$keyRow["REPORTING_TRANSACTION_NUMBER"])
        $null = $deleteCmd.Parameters.AddWithValue("@TRADE_CCY",                   $keyRow["TRADE_CCY"])
        $null = $deleteCmd.Parameters.AddWithValue("@TRADE_DATE",                  $keyRow["TRADE_DATE"])

        [void]$deleteCmd.ExecuteNonQuery()
    }

    $connection.Close()
    # Write-Log "Existing matching rows deleted from $tableName"

    ###########################################################################
    # Step 5: Bulk insert into SQL Server (existing functionality)
    ###########################################################################
    # Write-Log "Preparing SqlBulkCopy for table $tableName"

    $bulkCopy = New-Object System.Data.SqlClient.SqlBulkCopy($connStr)
    $bulkCopy.DestinationTableName = $tableName
    $bulkCopy.BatchSize = 10000

    # Map columns explicitly
    foreach ($col in $dt.Columns) {
        $bulkCopy.ColumnMappings.Add($col.ColumnName, $col.ColumnName) | Out-Null
    }

    # Write-Log "Executing bulk insert into $tableName"
    $bulkCopy.WriteToServer($dt)
    $bulkCopy.Close()
    # Write-Log "Bulk insert completed for $tableName"

    Write-Log "UBS Transaction load completed successfully"
}
catch {
    Write-Log "ERROR: $($_.Exception.Message)"
    Write-Host "ERROR: $($_.Exception.Message)"
    throw
}
