param(
    # Option 1: pass a specific file (e.g. from another script or Task Scheduler)
    [string] $ExcelPath,

    # Option 2: let the script pick the latest file from this folder:
    [string]   $Directory  = "C:\TradeBlotter\psscript\Bloomberg",
    [string[]] $Extensions = @("*.xlsx","*.xls","*.xlsm"),

    # ---------- Hard-coded SQL defaults ----------
    [string] $SqlServer   = "som-esh-uat-0\SQLEXPRESS",
    [string] $Database    = "TradeBlotter",
    [string] $Schema      = "src",
    [string] $TableAsset  = "bb_AssetPrices",
    [string] $TableFX     = "bb_NavOneFX",

    # ---------- Authentication (SQL auth by default) ----------
    [bool]   $UseSqlAuth  = $true,
    [string] $SqlUser     = "Som_API",
    [string] $SqlPassword = "Som_API@2025",

    # Excel header row for Asset sheet
    [int]    $HeaderRowAsset = 6
)

$ErrorActionPreference = "Stop"

# ===================== LOGGING SETUP =====================
$LogDir = "C:\TradeBlotter\psscript\logs"
if (-not (Test-Path -LiteralPath $LogDir)) {
    New-Item -ItemType Directory -Path $LogDir -Force | Out-Null
}

$logStamp = Get-Date -Format "yyyyMMdd_HHmmss"
$LogFile  = Join-Path $LogDir ("BB_Load_{0}.log" -f $logStamp)

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','WARN','ERROR')]
        [string]$Level = 'INFO'
    )
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "$ts [$Level] $Message"
    Write-Host $line
    Add-Content -LiteralPath $LogFile -Value $line
}

Write-Log "=================================================="  'INFO'
Write-Log "Bloomberg Data Load starting..."                    'INFO'
Write-Log "Script file: $($PSCommandPath)"                     'INFO'
Write-Log "=================================================="  'INFO'

try {
    # ===================== PICK EXCEL FILE =====================
    if ([string]::IsNullOrWhiteSpace($ExcelPath)) {
        $extList = $Extensions -join ", "
        Write-Log "No ExcelPath provided. Looking for latest file in '$Directory' (extensions: $extList)." 'INFO'

        if (-not (Test-Path -LiteralPath $Directory)) {
            throw "Directory not found: $Directory"
        }

        $allFiles = @()
        foreach ($ext in $Extensions) {
            $filesForExt = Get-ChildItem -LiteralPath $Directory -File -Filter $ext -ErrorAction SilentlyContinue
            if ($filesForExt) {
                $allFiles += $filesForExt
            }
        }

        if (-not $allFiles -or $allFiles.Count -eq 0) {
            throw "No files with extensions [$extList] found in: $Directory"
        }

        # Pick the single most recently modified file (no date restriction)
        $latestFile = $allFiles |
            Sort-Object LastWriteTime -Descending |
            Select-Object -First 1

        $ExcelPath = $latestFile.FullName
        Write-Log "Auto-selected latest file: $ExcelPath" 'INFO'
        Write-Log ("File LastWriteTime: {0}" -f $latestFile.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss")) 'INFO'
    }
    else {
        Write-Log "Using provided ExcelPath: $ExcelPath" 'INFO'
    }

    if (-not (Test-Path -LiteralPath $ExcelPath)) {
        throw "Excel file not found: $ExcelPath"
    }

    Write-Log "Excel to process: $ExcelPath" 'INFO'

    # ===================== MODULE IMPORT =====================
    function Ensure-Module {
        param([string]$Name)
        if (-not (Get-Module -ListAvailable -Name $Name)) {
            Write-Log "Module '$Name' not found. Attempting to install..." 'WARN'
            try {
                Install-Module $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                Write-Log "Module '$Name' installed successfully." 'INFO'
            } catch {
                Write-Log "Failed to install module '$Name': $($_.Exception.Message)" 'ERROR'
                throw
            }
        }
        Import-Module $Name -ErrorAction Stop
        Write-Log "Module '$Name' imported." 'INFO'
    }

    Ensure-Module -Name ImportExcel

    # ===================== SQL HELPERS =====================
    function Get-ConnectionString {
        param(
            [string]$Server,
            [string]$Db,
            [bool]  $UseSqlAuth,
            [string]$User,
            [string]$Pwd
        )
        if ($UseSqlAuth) {
            "Server=$Server;Database=$Db;User ID=$User;Password=$Pwd;TrustServerCertificate=True;"
        } else {
            "Server=$Server;Database=$Db;Integrated Security=True;TrustServerCertificate=True;"
        }
    }

    function Test-SqlConnection {
        param([string]$ConnectionString)
        Write-Log "Testing SQL connection..." 'INFO'
        $conn = New-Object System.Data.SqlClient.SqlConnection $ConnectionString
        try {
            $conn.Open()
            Write-Log "Successfully connected to SQL Server." 'INFO'
        } catch {
            Write-Log "ERROR: Could not connect to SQL Server: $($_.Exception.Message)" 'ERROR'
            throw
        } finally {
            if ($conn.State -eq 'Open') { $conn.Close() }
            $conn.Dispose()
        }
    }

    function Invoke-NonQuery {
        param(
            [string]$ConnectionString,
            [string]$Sql
        )
        $conn = New-Object System.Data.SqlClient.SqlConnection $ConnectionString
        try {
            $conn.Open()
            $cmd = $conn.CreateCommand()
            $cmd.CommandText = $Sql
            $cmd.ExecuteNonQuery() | Out-Null
        } finally {
            if ($conn.State -eq 'Open') { $conn.Close() }
            $conn.Dispose()
        }
    }

    function Sanitize-ColumnName {
        param([string]$Name)
        if ([string]::IsNullOrWhiteSpace($Name)) {
            return "Col_" + [guid]::NewGuid().ToString("N").Substring(0,8)
        }
        $n = $Name.Trim() -replace "[^\p{L}\p{Nd}_]", "_" -replace "_{2,}", "_"
        if ($n -match '^[0-9]') { $n = "_$n" }
        return $n
    }

    function Is-ErrorToken { param([string]$s) return $s -match '^(N/?A|NA|#N/?A|#NA|#VALUE!?|-|—)$' }

    function Clean-Decimal {
        param([object]$v)
        if ($null -eq $v) { return $null }
        $s = "$v".Trim()
        if ($s -eq "" -or (Is-ErrorToken $s)) { return $null }
        $neg = $false
        if ($s -match '^\((.+)\)$') { $neg = $true; $s = $Matches[1] }
        $s = $s -replace '[^\d\.\-]', ''
        if ($s -eq "" -or $s -eq ".") { return $null }
        try {
            $d = [decimal]::Parse($s,[System.Globalization.CultureInfo]::InvariantCulture)
            if ($neg) { $d = -$d }
            return $d
        } catch { return $null }
    }

    function Clean-Date {
        param([object]$v)
        if ($null -eq $v) { return $null }
        if ($v -is [datetime]) { return $v }
        if ($v -is [double] -or $v -is [int] -or $v -is [long]) {
            try { return [datetime]::FromOADate([double]$v) } catch {}
        }
        $s = "$v".Trim()
        if ($s -eq "" -or (Is-ErrorToken $s)) { return $null }
        $dt = [datetime]::MinValue
        $formats = @('dd/MM/yyyy','ddMMyyyy','yyyy-MM-dd','MM/dd/yyyy')
        foreach ($fmt in $formats) {
            if ([datetime]::TryParseExact($s,$fmt,$null,[System.Globalization.DateTimeStyles]::None,[ref]$dt)) {
                return $dt
            }
        }
        $num = 0.0
        if ([double]::TryParse($s,[ref]$num)) {
            try { return [datetime]::FromOADate($num) } catch {}
        }
        if ([datetime]::TryParse($s,[ref]$dt)) { return $dt }
        return $null
    }

    function Guess-Type {
        param([object[]]$Values)
        $nonEmpty = @($Values | Where-Object { $_ -ne $null -and "$_" -ne "" -and -not (Is-ErrorToken "$_") })
        if ($nonEmpty.Count -eq 0) { return "NVARCHAR" }
        if ($nonEmpty[0] -is [datetime]) { return "DATETIME" }
        $ok = 0
        foreach ($v in $nonEmpty) { if ($null -ne (Clean-Decimal $v)) { $ok++ } }
        if ($ok -ge [math]::Ceiling(0.8 * $nonEmpty.Count)) { return "DECIMAL" }
        $ok = 0
        foreach ($v in $nonEmpty) { if ($null -ne (Clean-Date $v)) { $ok++ } }
        if ($ok -ge [math]::Ceiling(0.8 * $nonEmpty.Count)) { return "DATETIME" }
        return "NVARCHAR"
    }

    function New-TypedDataTable {
        param([object[]]$Rows)
        $dt = New-Object System.Data.DataTable
        if (-not $Rows -or $Rows.Count -eq 0) {
            $null = $dt.Columns.Add('UpdatedOn', [datetime])
            $types = @{ UpdatedOn = "DATETIME2(7)" }
            return @{ DataTable = $dt; Types = $types }
        }
        $cols  = $Rows[0].PSObject.Properties.Name
        $types = @{}
        foreach ($c in $cols) {
            $values  = @($Rows | ForEach-Object { $_.$c })
            $colType = Guess-Type $values
            switch ($colType) {
                "DECIMAL"  { $null = $dt.Columns.Add($c, [decimal]);  $types[$c] = "DECIMAL(38,10)" }
                "DATETIME" { $null = $dt.Columns.Add($c, [datetime]); $types[$c] = "DATETIME2(7)" }
                default    { $null = $dt.Columns.Add($c, [string]);   $types[$c] = "NVARCHAR(255)" }
            }
        }
        if (-not $dt.Columns.Contains('UpdatedOn')) {
            $null = $dt.Columns.Add('UpdatedOn', [datetime])
            $types['UpdatedOn'] = "DATETIME2(7)"
        }
        $nowUtc = [DateTime]::UtcNow
        foreach ($r in $Rows) {
            $dr = $dt.NewRow()
            foreach ($c in $cols) {
                $t   = $dt.Columns[$c].DataType
                $val = $r.$c
                if     ($t -eq [decimal])  { $val = Clean-Decimal $val }
                elseif ($t -eq [datetime]) { $val = Clean-Date $val }
                else {
                    if ($null -ne $val) {
                        $s = "$val".Trim()
                        if (Is-ErrorToken $s) { $val = $null }
                        else { $val = $s }
                    }
                }
                if ($null -eq $val) { $dr[$c] = [DBNull]::Value } else { $dr[$c] = $val }
            }
            $dr['UpdatedOn'] = $nowUtc
            [void]$dt.Rows.Add($dr)
        }
        return @{ DataTable = $dt; Types = $types }
    }

    function New-Table {
        param(
            [string]    $ConnString,
            [string]    $Schema,
            [string]    $TableName,
            [hashtable] $NameMap,
            [hashtable] $SqlTypes
        )
        $colDefs = @()
        foreach ($k in $NameMap.Keys) {
            $colName = $NameMap[$k]
            $sqlType = $SqlTypes[$k]; if (-not $sqlType) { $sqlType = "NVARCHAR(255)" }
            $colDefs += "[$colName] $sqlType NULL"
        }
        $full = "[$Schema].[$TableName]"
        $ddl = @"
IF OBJECT_ID(N'$full','U') IS NULL
BEGIN
  CREATE TABLE $full (
    $(($colDefs -join ",`n    "))
  );
END
"@
        Invoke-NonQuery -ConnectionString $ConnString -Sql $ddl
    }

    function Ensure-UpdatedOnColumn {
        param(
            [string]$ConnectionString,
            [string]$Schema,
            [string]$TableName
        )
        $sql = @"
IF COL_LENGTH(N'[$Schema].[$TableName]', 'UpdatedOn') IS NULL
BEGIN
  ALTER TABLE [$Schema].[$TableName]
  ADD [UpdatedOn] DATETIME2(7) NULL;
END
"@
        Invoke-NonQuery -ConnectionString $ConnectionString -Sql $sql
    }

    function Get-TableColumnTypes {
        param(
            [string]$ConnectionString,
            [string]$Schema,
            [string]$TableName
        )
        $result = @{}
        $conn = New-Object System.Data.SqlClient.SqlConnection $ConnectionString
        try {
            $conn.Open()
            $cmd = $conn.CreateCommand()
            $cmd.CommandText = @"
SELECT COLUMN_NAME, DATA_TYPE
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_SCHEMA = @schema AND TABLE_NAME = @table
"@
            $null = $cmd.Parameters.Add("@schema",[System.Data.SqlDbType]::NVarChar,128)
            $cmd.Parameters["@schema"].Value = $Schema
            $null = $cmd.Parameters.Add("@table",[System.Data.SqlDbType]::NVarChar,128)
            $cmd.Parameters["@table"].Value = $TableName
            $r = $cmd.ExecuteReader()
            while ($r.Read()) {
                $colName  = $r["COLUMN_NAME"]
                $dataType = $r["DATA_TYPE"]
                $result[$colName] = "$dataType"
            }
            $r.Close()
        } finally {
            if ($conn.State -eq 'Open') { $conn.Close() }
            $conn.Dispose()
        }
        return $result
    }

    function Align-DataTableToSqlTypes {
        param(
            [System.Data.DataTable] $DataTable,
            [hashtable]             $NameMap,
            [hashtable]             $SqlTypes
        )
        foreach ($col in @($DataTable.Columns)) {
            $srcName  = $col.ColumnName
            $destName = $NameMap[$srcName]
            if (-not $destName) { continue }
            $sqlType = $SqlTypes[$destName]
            if (-not $sqlType) { continue }
            $sqlTypeLower = $sqlType.ToLower()
            if ($sqlTypeLower -like "decimal*" -or $sqlTypeLower -like "numeric*") {
                if ($col.DataType -ne [decimal]) {
                    $newColName = "${srcName}_dec_tmp"
                    $newCol = New-Object System.Data.DataColumn($newColName, [decimal])
                    $DataTable.Columns.Add($newCol) | Out-Null
                    foreach ($row in $DataTable.Rows) {
                        $clean = Clean-Decimal $row[$srcName]
                        if ($null -eq $clean) { $row[$newColName] = [DBNull]::Value } else { $row[$newColName] = $clean }
                    }
                    $DataTable.Columns.Remove($srcName)
                    $newCol.ColumnName = $srcName
                } else {
                    foreach ($row in $DataTable.Rows) {
                        $clean = Clean-Decimal $row[$srcName]
                        if ($null -eq $clean) { $row[$srcName] = [DBNull]::Value } else { $row[$srcName] = $clean }
                    }
                }
            }
            elseif ($sqlTypeLower -in @("datetime","datetime2","smalldatetime","date")) {
                if ($col.DataType -ne [datetime]) {
                    $newColName = "${srcName}_dt_tmp"
                    $newCol = New-Object System.Data.DataColumn($newColName, [datetime])
                    $DataTable.Columns.Add($newCol) | Out-Null
                    foreach ($row in $DataTable.Rows) {
                        $clean = Clean-Date $row[$srcName]
                        if ($null -eq $clean) { $row[$newColName] = [DBNull]::Value } else { $row[$newColName] = $clean }
                    }
                    $DataTable.Columns.Remove($srcName)
                    $newCol.ColumnName = $srcName
                } else {
                    foreach ($row in $DataTable.Rows) {
                        $clean = Clean-Date $row[$srcName]
                        if ($null -eq $clean) { $row[$srcName] = [DBNull]::Value } else { $row[$srcName] = $clean }
                    }
                }
            }
        }
    }

    function BulkCopy {
        param(
            [string]                 $ConnString,
            [string]                 $Schema,
            [string]                 $TableName,
            [System.Data.DataTable]  $DataTable,
            [hashtable]              $NameMap
        )
        if (-not $DataTable -or $DataTable.Rows.Count -eq 0) {
            Write-Log "No rows to copy into $Schema.$TableName. Skipping." 'WARN'
            return
        }
        Write-Log "Bulk copying $($DataTable.Rows.Count) rows into $Schema.$TableName..." 'INFO'
        $conn = New-Object System.Data.SqlClient.SqlConnection $ConnString
        $conn.Open()
        try {
            $bulk = New-Object System.Data.SqlClient.SqlBulkCopy $conn
            $bulk.DestinationTableName = "[$Schema].[$TableName]"
            foreach ($col in $DataTable.Columns) {
                $source = $col.ColumnName
                $dest   = $NameMap[$source]; if (-not $dest) { $dest = (Sanitize-ColumnName $source) }
                [void]$bulk.ColumnMappings.Add($source, $dest)
            }
            $bulk.WriteToServer($DataTable)
        } finally {
            if ($conn.State -eq 'Open') { $conn.Close() }
            $conn.Dispose()
        }
    }

    function Ensure-FXTable {
        param(
            [string]$ConnectionString,
            [string]$Schema,
            [string]$TableName
        )
        $sql = @"
IF OBJECT_ID(N'[$Schema].[$TableName]', 'U') IS NULL
BEGIN
    CREATE TABLE [$Schema].[$TableName] (
        [Currency] NVARCHAR(10) NULL,
        [RateDate] DATETIME2(7) NULL,
        [Rate]     DECIMAL(38,10) NULL,
        [UpdatedOn] DATETIME2(7) NULL
    );
END
ELSE
BEGIN
    IF COL_LENGTH(N'[$Schema].[$TableName]', 'Currency') IS NULL
        ALTER TABLE [$Schema].[$TableName] ADD [Currency] NVARCHAR(10) NULL;

    IF COL_LENGTH(N'[$Schema].[$TableName]', 'RateDate') IS NULL
        ALTER TABLE [$Schema].[$TableName] ADD [RateDate] DATETIME2(7) NULL;

    IF COL_LENGTH(N'[$Schema].[$TableName]', 'Rate') IS NULL
        ALTER TABLE [$Schema].[$TableName] ADD [Rate] DECIMAL(38,10) NULL;

    IF COL_LENGTH(N'[$Schema].[$TableName]', 'UpdatedOn') IS NULL
        ALTER TABLE [$Schema].[$TableName] ADD [UpdatedOn] DATETIME2(7) NULL;
END
"@
        Invoke-NonQuery -ConnectionString $ConnectionString -Sql $sql
    }

    # ===================== SQL CONNECTION =====================
    $cs = Get-ConnectionString -Server $SqlServer -Db $Database -UseSqlAuth $UseSqlAuth -User $SqlUser -Pwd $SqlPassword
    Test-SqlConnection -ConnectionString $cs

    # ===================== ASSET LOAD =====================
    Write-Log "Reading Asset sheet 'Asset prices' (start row $HeaderRowAsset)..." 'INFO'
    $assetSheet = "Asset prices"
    $asset = Import-Excel -Path $ExcelPath -WorksheetName $assetSheet -StartRow $HeaderRowAsset
    $asset = $asset | Where-Object { $_."Bloomberg ticker" -or $_."Name" }
    Write-Log ("Asset rows read: {0}" -f $asset.Count) 'INFO'

    $assetRows   = @($asset)
    $assetDTInfo = New-TypedDataTable -Rows $assetRows
    $assetDT     = $assetDTInfo.DataTable
    $assetTypes  = $assetDTInfo.Types

    $assetMap = @{}
    foreach ($c in $assetDT.Columns.ColumnName) { $assetMap[$c] = (Sanitize-ColumnName $c) }

    New-Table -ConnString $cs -Schema $Schema -TableName $TableAsset -NameMap $assetMap -SqlTypes $assetTypes
    Ensure-UpdatedOnColumn -ConnectionString $cs -Schema $Schema -TableName $TableAsset

    $assetSqlTypes = Get-TableColumnTypes -ConnectionString $cs -Schema $Schema -TableName $TableAsset
    Align-DataTableToSqlTypes -DataTable $assetDT -NameMap $assetMap -SqlTypes $assetSqlTypes

    BulkCopy -ConnString $cs -Schema $Schema -TableName $TableAsset -DataTable $assetDT -NameMap $assetMap
    Write-Log ("Loaded {0} rows into {1}.{2}" -f $assetDT.Rows.Count, $Schema, $TableAsset) 'INFO'

    # ===================== FX LOAD =====================
    $fxSheet = "Nav One FX"
    try {
        Write-Log "Reading FX sheet '$fxSheet'..." 'INFO'
        $fxRaw = Import-Excel -Path $ExcelPath -WorksheetName $fxSheet -NoHeader
        Write-Log ("FX raw rows read: {0}" -f $fxRaw.Count) 'INFO'

        $fxDT = New-Object System.Data.DataTable
        $null = $fxDT.Columns.Add('Currency', [string])
        $null = $fxDT.Columns.Add('RateDate', [datetime])
        $null = $fxDT.Columns.Add('Rate',     [decimal])
        $null = $fxDT.Columns.Add('UpdatedOn',[datetime])

        $nowUtc = [DateTime]::UtcNow
        foreach ($r in $fxRaw) {
            if (-not $r.P1) { continue }
            $dr = $fxDT.NewRow()
            $dr['Currency'] = "$($r.P1)"
            $rd   = Clean-Date $r.P2
            if ($null -eq $rd) { $dr['RateDate'] = [DBNull]::Value } else { $dr['RateDate'] = $rd }
            $rate = Clean-Decimal $r.P3
            if ($null -eq $rate) { $dr['Rate'] = [DBNull]::Value } else { $dr['Rate'] = $rate }
            $dr['UpdatedOn'] = $nowUtc
            [void]$fxDT.Rows.Add($dr)
        }

        Write-Log ("FX rows prepared: {0}" -f $fxDT.Rows.Count) 'INFO'

        Ensure-FXTable -ConnectionString $cs -Schema $Schema -TableName $TableFX

        $fxMap = @{
            'Currency' = 'Currency'
            'RateDate' = 'RateDate'
            'Rate'     = 'Rate'
            'UpdatedOn'= 'UpdatedOn'
        }

        BulkCopy -ConnString $cs -Schema $Schema -TableName $TableFX -DataTable $fxDT -NameMap $fxMap
        Write-Log ("Loaded {0} rows into {1}.{2}" -f $fxDT.Rows.Count, $Schema, $TableFX) 'INFO'
    } catch {
        Write-Log "FX load failed or FX sheet not found. FX data will be skipped." 'WARN'
        Write-Log $_.Exception.Message 'WARN'
    }

    Write-Log "Bloomberg Data Load completed successfully." 'INFO'
    Write-Log "==================================================" 'INFO'
    exit 0
}
catch {
    Write-Log "UNHANDLED ERROR: $($_.Exception.Message)" 'ERROR'
    if ($_.ScriptStackTrace) {
        Write-Log "STACK: $($_.ScriptStackTrace)" 'ERROR'
    }
    Write-Log "Script is exiting with failure." 'ERROR'
    exit 1
}
