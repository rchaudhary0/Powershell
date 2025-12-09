param(
    # One or more Excel files (.xlsm, .xlsx, etc.)
    [Parameter(Mandatory = $true)]
    [Alias('ExcelPath')]
    [string[]] $ExcelPaths,

    # ---- DEFAULTS FOR YOUR ENVIRONMENT ----
    [string] $SqlServer      = "localhost",
    [string] $Database       = "TradeBlotter_V2",
    [string] $Schema         = "src",

    [string] $TableAsset     = "bb_AssetPrices",
    [string] $TableFX        = "bb_NavOneFX",

    # Sheet names that exist in *each* Excel file
    [string[]] $AssetSheets  = @("Asset prices"),
    [string[]] $FxSheets     = @("Nav One FX"),

    # Header row for Asset sheets (same across all files)
    [int] $HeaderRowAsset    = 6,

    # Auth + typing
    [switch] $UseSqlAuth,               # defaulted to $true below
    [string] $SqlUser        = "Ezo_dbuser",
    [string] $SqlPassword    = "Ezo098761234511",



    # Whether to try to infer types for *new* tables only (existing tables always follow SQL schema)
    [switch] $Typed,

    # Coerce we’ll default to $true (used when Typed or when SQL schema uses DECIMAL/DATETIME)
    [switch] $Coerce
)

$ErrorActionPreference = "Stop"

# ---------- default switches if not passed ----------
if (-not $PSBoundParameters.ContainsKey('UseSqlAuth')) {
    $UseSqlAuth = $true
}
if (-not $PSBoundParameters.ContainsKey('Coerce')) {
    $Coerce = $true
}
if (-not $PSBoundParameters.ContainsKey('Typed')) {
    $Typed = $false
}

function Ensure-Module {
    param([string]$Name)
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        Install-Module $Name -Scope CurrentUser -Force -AllowClobber
    }
    Import-Module $Name -ErrorAction Stop
}

Ensure-Module -Name ImportExcel

function Get-ConnectionString {
    param([string]$Server, [string]$Db, [switch]$UseSqlAuth, [string]$User, [string]$Pwd)
    if ($UseSqlAuth) { "Server=$Server;Database=$Db;User ID=$User;Password=$Pwd;TrustServerCertificate=True;" }
    else { "Server=$Server;Database=$Db;Integrated Security=True;TrustServerCertificate=True;" }
}

function Invoke-NonQuery { 
    param([string]$ConnectionString, [string]$Sql)
    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnectionString
    try { 
        $conn.Open()
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = $Sql
        $cmd.ExecuteNonQuery() | Out-Null 
    }
    finally { $conn.Close() }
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

# --------- Parsing helpers ---------
function Clean-Decimal {
    param([object]$v)
    if ($null -eq $v) { return $null }
    $s = "$v".Trim()
    if ($s -eq "" -or $s -match '^(N/?A|NA|-|—)$') { return $null }
    # handle parentheses for negatives, remove currency symbols/commas/%
    $neg = $false
    if ($s -match '^\((.+)\)$') { $neg = $true; $s = $Matches[1] }
    $s = $s -replace '[^\d\.\-]', ''   # keep digits, dot, minus
    if ($s -eq "" -or $s -eq ".") { return $null }
    try {
        $d = [decimal]::Parse($s, [System.Globalization.CultureInfo]::InvariantCulture)
        if ($neg) { $d = -$d }
        return $d
    } catch { return $null }
}

function Clean-Date {
    param([object]$v)
    if ($null -eq $v) { return $null }
    $s = "$v".Trim()
    if ($s -eq "") { return $null }

    if ($v -is [datetime]) { return $v }

    try {
        $dt = [datetime]$s
        return $dt
    } catch {
        return $null
    }
}

function Guess-Type {
    param([object[]]$Values)
    $nonEmpty = @($Values | Where-Object { $_ -ne $null -and "$_" -ne "" })
    if ($nonEmpty.Count -eq 0) { return "NVARCHAR" }
    # try decimal
    $ok = 0
    foreach ($v in $nonEmpty) { if ($null -ne (Clean-Decimal $v)) { $ok++ } }
    if ($ok -ge [math]::Ceiling(0.8 * $nonEmpty.Count)) { return "DECIMAL" }
    # try date
    $ok = 0
    foreach ($v in $nonEmpty) { if ($null -ne (Clean-Date $v)) { $ok++ } }
    if ($ok -ge [math]::Ceiling(0.8 * $nonEmpty.Count)) { return "DATETIME" }
    return "NVARCHAR"
}

# ----- Read existing SQL schema (if table already exists) -----
function Get-TableSchema {
    param(
        [string]$ConnString,
        [string]$Schema,
        [string]$TableName
    )
    $result = @{}
    $sql = @"
SELECT COLUMN_NAME, DATA_TYPE
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_SCHEMA = '$Schema'
  AND TABLE_NAME   = '$TableName';
"@
    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnString
    try {
        $conn.Open()
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = $sql
        $r = $cmd.ExecuteReader()
        while ($r.Read()) {
            $col = $r["COLUMN_NAME"]
            $dt  = $r["DATA_TYPE"]
            $result[$col] = $dt
        }
        $r.Close()
    } finally {
        $conn.Close()
    }
    return $result
}

function New-TypedDataTable {
    param(
        [object[]]$Rows,
        [switch]$Typed,
        [switch]$Coerce,
        [hashtable]$SqlSchema  # keys: *sanitized* column name, value: SQL data type
    )

    $dt = New-Object System.Data.DataTable

    if (-not $Rows -or $Rows.Count -eq 0) {
        $null = $dt.Columns.Add('UpdatedOn', [datetime])
        return ,@{ DataTable=$dt; Types=@{ UpdatedOn = "DATETIME2(7)" } }
    }

    $cols  = $Rows[0].PSObject.Properties.Name
    $types = @{}

    foreach ($c in $cols) {
        $san = Sanitize-ColumnName $c
        $sqlType = $null

        if ($SqlSchema -and $SqlSchema.ContainsKey($san)) {
            $sqlType = $SqlSchema[$san].ToUpper()
        }

        if ($sqlType) {
            switch ($sqlType) {
                # numeric-ish
                'DECIMAL'     { $null = $dt.Columns.Add($c, [decimal]); $types[$c] = "DECIMAL(38,10)" }
                'NUMERIC'     { $null = $dt.Columns.Add($c, [decimal]); $types[$c] = "DECIMAL(38,10)" }
                'MONEY'       { $null = $dt.Columns.Add($c, [decimal]); $types[$c] = "DECIMAL(19,4)" }
                'SMALLMONEY'  { $null = $dt.Columns.Add($c, [decimal]); $types[$c] = "DECIMAL(10,4)" }
                'FLOAT'       { $null = $dt.Columns.Add($c, [double]);  $types[$c] = "FLOAT" }
                'REAL'        { $null = $dt.Columns.Add($c, [double]);  $types[$c] = "REAL" }
                # date/time-ish
                'DATETIME'      { $null = $dt.Columns.Add($c, [datetime]); $types[$c] = "DATETIME" }
                'DATETIME2'     { $null = $dt.Columns.Add($c, [datetime]); $types[$c] = "DATETIME2(7)" }
                'SMALLDATETIME' { $null = $dt.Columns.Add($c, [datetime]); $types[$c] = "SMALLDATETIME" }
                'DATE'          { $null = $dt.Columns.Add($c, [datetime]); $types[$c] = "DATE" }
                'TIME'          { $null = $dt.Columns.Add($c, [datetime]); $types[$c] = "DATETIME2(7)" }
                default         { $null = $dt.Columns.Add($c, [string]);  $types[$c] = "NVARCHAR(255)" }
            }
        }
        else {
            # NEW TABLE / COLUMN: either guessed or string
            if (-not $Typed) {
                $null = $dt.Columns.Add($c, [string])
                $types[$c] = "NVARCHAR(255)"
            } else {
                $sample = @()
                foreach ($r in $Rows) { $sample += $r.$c }
                $colType = Guess-Type $sample
                switch ($colType) {
                    "DECIMAL"  { $null = $dt.Columns.Add($c, [decimal]); $types[$c] = "DECIMAL(38,10)" }
                    "DATETIME" { $null = $dt.Columns.Add($c, [datetime]); $types[$c] = "DATETIME2(7)" }
                    default    { $null = $dt.Columns.Add($c, [string]);  $types[$c] = "NVARCHAR(255)" }
                }
            }
        }
    }

    # Always add UpdatedOn column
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

            if ($t -eq [decimal]) {
                if ($Coerce) { $val = Clean-Decimal $val } else { $val = [decimal]$val }
            }
            elseif ($t -eq [double]) {
                if ($null -ne $val -and "$val".Trim() -ne "") {
                    try {
                        $val = [double]::Parse("$val", [System.Globalization.CultureInfo]::InvariantCulture)
                    } catch {
                        $val = $null
                    }
                } else {
                    $val = $null
                }
            }
            elseif ($t -eq [datetime]) {
                if ($Coerce) { 
                    $val = Clean-Date $val 
                } else {
                    if ($null -ne $val -and "$val".Trim() -ne "") {
                        try {
                            $val = [datetime]$val
                        } catch {
                            $val = $null
                        }
                    } else {
                        $val = $null
                    }
                }
            }
            else {
                # string
                $val = if ($null -eq $val) { $null } else { "$val" }
            }

            if ($null -eq $val) { $dr[$c] = [DBNull]::Value } else { $dr[$c] = $val }
        }

        $dr['UpdatedOn'] = $nowUtc
        [void]$dt.Rows.Add($dr)
    }

    return ,@{ DataTable=$dt; Types=$types }
}

function New-Table {
    param(
        [string]$ConnString, [string]$Schema, [string]$TableName,
        [hashtable]$NameMap, [hashtable]$SqlTypes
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
    param([string]$ConnectionString, [string]$Schema, [string]$TableName)
    $sql = @"
IF OBJECT_ID(N'[$Schema].[$TableName]','U') IS NOT NULL
AND COL_LENGTH(N'[$Schema].[$TableName]', 'UpdatedOn') IS NULL
BEGIN
  ALTER TABLE [$Schema].[$TableName]
  ADD [UpdatedOn] DATETIME2(7) NOT NULL DEFAULT SYSUTCDATETIME();
END
"@
    Invoke-NonQuery -ConnectionString $ConnectionString -Sql $sql
}

function BulkCopy {
    param(
        [string]$ConnString,
        [string]$Schema,
        [string]$TableName,
        [System.Data.DataTable]$DataTable,
        [hashtable]$NameMap,
        [hashtable]$SqlSchema  # can be empty for new tables
    )
    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnString
    $conn.Open()
    try {
        $bulk = New-Object System.Data.SqlClient.SqlBulkCopy $conn
        $bulk.DestinationTableName = "[$Schema].[$TableName]"

        foreach ($col in $DataTable.Columns) {
            $source = $col.ColumnName
            $dest   = $NameMap[$source]; if (-not $dest) { $dest = (Sanitize-ColumnName $source) }

            # If we know the SQL schema (existing table), only map columns that exist
            if ($SqlSchema -and $SqlSchema.Count -gt 0) {
                if (-not $SqlSchema.ContainsKey($dest)) {
                    continue
                }
            }

            [void]$bulk.ColumnMappings.Add($source, $dest)
        }

        $bulk.WriteToServer($DataTable)
    } finally {
        $conn.Close()
    }
}

# --- delete existing rows in bb_AssetPrices for dates in this batch ---
function Remove-ExistingAssetRowsForDates {
    param(
        [string]$ConnectionString,
        [string]$Schema,
        [string]$TableName,
        [System.Data.DataTable]$DataTable
    )

    $todayCol = "Today"
    $valCol   = "Valuation_Date"

    $todayDates = @()
    $valDates   = @()

    if ($DataTable.Columns.Contains($todayCol)) {
        $todayDates = $DataTable.Rows |
            ForEach-Object { $_[$todayCol] } |
            Where-Object { $_ -ne $null -and "$_" -ne "" } |
            Sort-Object -Unique
    }

    if ($DataTable.Columns.Contains($valCol)) {
        $valDates = $DataTable.Rows |
            ForEach-Object { $_[$valCol] } |
            Where-Object { $_ -ne $null -and "$_" -ne "" } |
            Sort-Object -Unique
    }

    if (($todayDates.Count -eq 0) -and ($valDates.Count -eq 0)) {
        return
    }

    $todayLits = @()
    foreach ($d in $todayDates) {
        $dt = $null
        if ($d -is [datetime]) {
            $dt = $d
        } else {
            try { $dt = [datetime]$d } catch { $dt = $null }
        }
        if ($dt -ne $null) {
            $todayLits += "'" + $dt.ToString("yyyy-MM-dd") + "'"
        }
    }

    $valLits = @()
    foreach ($d in $valDates) {
        $dt = $null
        if ($d -is [datetime]) {
            $dt = $d
        } else {
            try { $dt = [datetime]$d } catch { $dt = $null }
        }
        if ($dt -ne $null) {
            $valLits += "'" + $dt.ToString("yyyy-MM-dd") + "'"
        }
    }

    $conditions = @()
    if ($todayLits.Count -gt 0) {
        $conditions += "[Today] IN (" + ($todayLits -join ",") + ")"
    }
    if ($valLits.Count -gt 0) {
        $conditions += "[Valuation_Date] IN (" + ($valLits -join ",") + ")"
    }

    if ($conditions.Count -eq 0) { return }

    $where = $conditions -join " OR "
    $full  = "[$Schema].[$TableName]"
    $sql   = "DELETE FROM $full WHERE $where;"

    # Write-Host "    Deleting existing rows for matching Today / Valuation_Date from $full ..." -ForegroundColor Yellow
    Invoke-NonQuery -ConnectionString $ConnectionString -Sql $sql
}

# --- delete existing rows in bb_NavOneFX for RateDate(s) in this batch ---
function Remove-ExistingFxRowsForDates {
    param(
        [string]$ConnectionString,
        [string]$Schema,
        [string]$TableName,
        [System.Data.DataTable]$DataTable
    )

    $dateCol = "RateDate"
    if (-not $DataTable.Columns.Contains($dateCol)) {
        return
    }

    $fxDates = $DataTable.Rows |
        ForEach-Object { $_[$dateCol] } |
        Where-Object { $_ -ne $null -and "$_" -ne "" } |
        Sort-Object -Unique

    if ($fxDates.Count -eq 0) { return }

    $dateLits = @()
    foreach ($d in $fxDates) {
        if ($d -is [datetime]) {
            $dateLits += "'" + $d.ToString("yyyy-MM-dd") + "'"
        } else {
            $s = "$d".Trim()
            if ($s -ne "") {
                $s = $s -replace "'", "''"
                $dateLits += "'" + $s + "'"
            }
        }
    }

    if ($dateLits.Count -eq 0) { return }

    $full = "[$Schema].[$TableName]"
    $sql  = "DELETE FROM $full WHERE [RateDate] IN (" + ($dateLits -join ",") + ");"

    # Write-Host "    Deleting existing FX rows for matching RateDate from $full ..." -ForegroundColor Yellow
    Invoke-NonQuery -ConnectionString $ConnectionString -Sql $sql
}

# ------- Connection string (once) -------
$cs = Get-ConnectionString -Server $SqlServer -Db $Database -UseSqlAuth:$UseSqlAuth -User $SqlUser -Pwd $SqlPassword

# Read existing SQL schemas (if any)
$assetSchema = Get-TableSchema -ConnString $cs -Schema $Schema -TableName $TableAsset
$fxSchema    = Get-TableSchema -ConnString $cs -Schema $Schema -TableName $TableFX

$assetTableExists = $assetSchema.Count -gt 0
$fxTableExists    = $fxSchema.Count -gt 0

$assetTableReady = $false
$fxTableReady    = $false

foreach ($ExcelPath in $ExcelPaths) {
    if (-not (Test-Path $ExcelPath)) { 
        Write-Warning "Excel file not found: $ExcelPath. Skipping."
        continue 
    }

    Write-Host ""
    Write-Host "Processing Excel file: $ExcelPath" -ForegroundColor Cyan

    # --------- ASSET SHEETS FOR THIS FILE ---------
    foreach ($assetSheet in $AssetSheets) {

        $asset = Import-Excel -Path $ExcelPath -WorksheetName $assetSheet -StartRow $HeaderRowAsset -ErrorAction Stop

        # Filter rows with at least Bloomberg ticker or Name
        $asset = $asset | Where-Object { $_."Bloomberg ticker" -or $_."Name" }

        # Replace any value starting with "#" with NULL (e.g. #N/A, #N/A Field Not Applicable, etc.)
        $asset = $asset | ForEach-Object {
            foreach ($prop in $_.PSObject.Properties) {
                if ($prop.Value -is [string] -and $prop.Value.Trim() -match '^#') {
                    $prop.Value = $null
                }
            }
            $_
        }

        if (-not $asset) {
            Write-Host "    No rows found in Asset sheet '$assetSheet' after filtering. Skipping." -ForegroundColor Yellow
            continue
        }

        $assetRows   = @($asset)
        $assetDTInfo = New-TypedDataTable -Rows $assetRows -Typed:$Typed -Coerce:$Coerce -SqlSchema $assetSchema
        $assetDT     = $assetDTInfo.DataTable
        $assetTypes  = $assetDTInfo.Types

        $assetMap = @{}
        foreach ($c in $assetDT.Columns.ColumnName) {
            $assetMap[$c] = (Sanitize-ColumnName $c)
        }

        if (-not $assetTableReady) {
            if (-not $assetTableExists) {
                New-Table -ConnString $cs -Schema $Schema -TableName $TableAsset -NameMap $assetMap -SqlTypes $assetTypes
                # Refresh schema after creation
                $assetSchema = Get-TableSchema -ConnString $cs -Schema $Schema -TableName $TableAsset
                $assetTableExists = $true
            }
            Ensure-UpdatedOnColumn -ConnectionString $cs -Schema $Schema -TableName $TableAsset
            $assetTableReady = $true
        }

        # Delete only rows for dates being uploaded (Today / Valuation_Date)
        Remove-ExistingAssetRowsForDates -ConnectionString $cs -Schema $Schema -TableName $TableAsset -DataTable $assetDT

        BulkCopy -ConnString $cs -Schema $Schema -TableName $TableAsset -DataTable $assetDT -NameMap $assetMap -SqlSchema $assetSchema
        Write-Host "    Loaded $($assetDT.Rows.Count) rows from '$assetSheet' in '$([System.IO.Path]::GetFileName($ExcelPath))' " -ForegroundColor Green
    }

    # --------- FX SHEETS FOR THIS FILE ---------
    foreach ($fxSheet in $FxSheets) {

        $fxRaw = Import-Excel -Path $ExcelPath -WorksheetName $fxSheet -NoHeader -ErrorAction Stop

        if (-not $fxRaw) {
            Write-Host "    No rows found in FX sheet '$fxSheet'. Skipping." -ForegroundColor Yellow
            continue
        }

        $fx = $fxRaw | Select-Object @{n='Currency';e={$_.P1}},
                           @{ Name='RateDate'; Expression = { 
                                # Excel has ddMMyyyy (e.g. 05082025) – parse to DateTime
                                try {
                                    [datetime]::ParseExact($_.P2.ToString(), 'ddMMyyyy', $null)
                                } catch {
                                    $null
                                }
                             } },
                           @{n='Rate';e={$_.P3}}

        $fxRows   = @($fx)
        $fxDTInfo = New-TypedDataTable -Rows $fxRows -Typed:$Typed -Coerce:$Coerce -SqlSchema $fxSchema
        $fxDT     = $fxDTInfo.DataTable
        $fxTypes  = $fxDTInfo.Types

        $fxMap = @{}
        foreach ($c in $fxDT.Columns.ColumnName) {
            $fxMap[$c] = (Sanitize-ColumnName $c)
        }

        if (-not $fxTableReady) {
            if (-not $fxTableExists) {
                New-Table -ConnString $cs -Schema $Schema -TableName $TableFX -NameMap $fxMap -SqlTypes $fxTypes
                $fxSchema = Get-TableSchema -ConnString $cs -Schema $Schema -TableName $TableFX
                $fxTableExists = $true
            }
            Ensure-UpdatedOnColumn -ConnectionString $cs -Schema $Schema -TableName $TableFX
            $fxTableReady = $true
        }

        # Delete only rows for RateDate(s) being uploaded for FX
        Remove-ExistingFxRowsForDates -ConnectionString $cs -Schema $Schema -TableName $TableFX -DataTable $fxDT

        BulkCopy -ConnString $cs -Schema $Schema -TableName $TableFX -DataTable $fxDT -NameMap $fxMap -SqlSchema $fxSchema
        Write-Host "    Loaded $($fxDT.Rows.Count) rows from '$fxSheet' in '$([System.IO.Path]::GetFileName($ExcelPath))' " -ForegroundColor Green
    }
}

Write-Host ""
Write-Host "All files processed." -ForegroundColor Cyan
