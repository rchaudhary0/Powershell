
param(
    [Parameter(Mandatory=$true)] [string] $ExcelPath,
    [Parameter(Mandatory=$true)] [string] $SqlServer,
    [Parameter(Mandatory=$true)] [string] $Database,
    [string] $Schema = "src",
    [string] $TableAsset = "bb_AssetPrices",
    [string] $TableFX = "bb_NavOneFX",
    [switch] $UseSqlAuth,
    [string] $SqlUser,
    [string] $SqlPassword,
    [switch] $Typed,                    # infer SQL types (decimal/datetime) where possible
    [switch] $Coerce = $true,           # coerce strings to decimal/datetime when Typed
    [int] $HeaderRowAsset = 6
)

$ErrorActionPreference = "Stop"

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

function Invoke-NonQuery { param([string]$ConnectionString, [string]$Sql)
    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnectionString
    try { $conn.Open(); $cmd = $conn.CreateCommand(); $cmd.CommandText = $Sql; $cmd.ExecuteNonQuery() | Out-Null }
    finally { $conn.Close() }
}

function Sanitize-ColumnName { param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return "Col_" + [guid]::NewGuid().ToString("N").Substring(0,8) }
    $n = $Name.Trim() -replace "[^\p{L}\p{Nd}_]", "_" -replace "_{2,}", "_"
    if ($n -match '^[0-9]') { $n = "_$n" }
    return $n
}

# --------- Parsing helpers (numeric/date coercion) ---------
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
    $dt = [datetime]::MinValue
    if ([datetime]::TryParse($s, [ref]$dt)) { return $dt }
    return $null
}

function Guess-Type {
    param([object[]]$Values)
    # Decide between DECIMAL, DATETIME2, NVARCHAR based on success ratio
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

function New-TypedDataTable {
    param([object[]]$Rows, [switch]$Typed, [switch]$Coerce)
    $dt = New-Object System.Data.DataTable
    if (-not $Rows -or $Rows.Count -eq 0) {
        # Still add UpdatedOn column so schema is consistent
        $null = $dt.Columns.Add('UpdatedOn', [datetime])
        return ,@{ DataTable=$dt; Types=@{ UpdatedOn = "DATETIME2(7)" } }
    }
    $cols = $Rows[0].PSObject.Properties.Name
    $types = @{}
    foreach ($c in $cols) {
        $colType = "NVARCHAR"
        if ($Typed) {
            $sample = @()
            foreach ($r in $Rows) { $sample += $r.$c }
            $colType = Guess-Type $sample
        }
        switch ($colType) {
            "DECIMAL"  { $null = $dt.Columns.Add($c, [decimal]); $types[$c] = "DECIMAL(38,10)" }
            "DATETIME" { $null = $dt.Columns.Add($c, [datetime]); $types[$c] = "DATETIME2(7)" }
            default    { $null = $dt.Columns.Add($c, [string]);  $types[$c] = "NVARCHAR(255)" }
        }
    }
    # Always add UpdatedOn column (UTC)
    if (-not $dt.Columns.Contains('UpdatedOn')) {
        $null = $dt.Columns.Add('UpdatedOn', [datetime])
        $types['UpdatedOn'] = "DATETIME2(7)"
    }
    $nowUtc = [DateTime]::UtcNow
    foreach ($r in $Rows) {
        $dr = $dt.NewRow()
        foreach ($c in $cols) {
            $t = $dt.Columns[$c].DataType
            $val = $r.$c
            if ($Typed -and $Coerce) {
                if ($t -eq [decimal])  { $val = Clean-Decimal $val }
                elseif ($t -eq [datetime]) { $val = Clean-Date $val }
                else { $val = if ($null -eq $val) { $null } else { "$val" } }
            } else {
                $val = if ($null -eq $val) { $null } else { "$val" } }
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
IF COL_LENGTH(N'[$Schema].[$TableName]', 'UpdatedOn') IS NULL
BEGIN
  ALTER TABLE [$Schema].[$TableName]
  ADD [UpdatedOn] DATETIME2(7) NOT NULL DEFAULT SYSUTCDATETIME();
END
"@
    Invoke-NonQuery -ConnectionString $ConnectionString -Sql $sql
}

function BulkCopy {
    param(
        [string]$ConnString, [string]$Schema, [string]$TableName,
        [System.Data.DataTable]$DataTable, [hashtable]$NameMap
    )
    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnString
    $conn.Open()
    try {
        $bulk = New-Object System.Data.SqlClient.SqlBulkCopy $conn
        $bulk.DestinationTableName = "[$Schema].[$TableName]"
        foreach ($col in $DataTable.Columns) {
            $source = $col.ColumnName
            $dest = $NameMap[$source]; if (-not $dest) { $dest = (Sanitize-ColumnName $source) }
            [void]$bulk.ColumnMappings.Add($source, $dest)
        }
        $bulk.WriteToServer($DataTable)
    } finally { $conn.Close() }
}

# ------- Read Excel -------
if (-not (Test-Path $ExcelPath)) { throw "Excel file not found: $ExcelPath" }
Write-Host "Reading Excel: $ExcelPath" -ForegroundColor Cyan

$assetSheet = "Asset prices"
$asset = Import-Excel -Path $ExcelPath -WorksheetName $assetSheet -StartRow $HeaderRowAsset
$asset = $asset | Where-Object { $_."Bloomberg ticker" -or $_."Name" }

$fxSheet = "Nav One FX"
$fxRaw = Import-Excel -Path $ExcelPath -WorksheetName $fxSheet -NoHeader
$fx = $fxRaw | Select-Object @{n='Currency';e={$_.P1}},
                        #@{n='RateDate';e={$_.P2}},
						@{ Name='RateDate'; Expression = { ([datetime]::ParseExact($_.P2.ToString(), 'ddMMyyyy', $null)).ToString('dd/MM/yyyy') } },
                        @{n='Rate';e={$_.P3}}

# ------- Build typed DataTables (with coercion) -------
$assetRows = @($asset)
$assetDTInfo = New-TypedDataTable -Rows $assetRows -Typed:$Typed -Coerce:$Coerce
$assetDT = $assetDTInfo.DataTable
$assetTypes = $assetDTInfo.Types

$fxRows = @($fx)
$fxDTInfo = New-TypedDataTable -Rows $fxRows -Typed:$true -Coerce:$true  # FX should be typed
$fxDT = $fxDTInfo.DataTable
$fxTypes = $fxDTInfo.Types

# ------- Create/ensure tables & UpdatedOn column -------
$cs = Get-ConnectionString -Server $SqlServer -Db $Database -UseSqlAuth:$UseSqlAuth -User $SqlUser -Pwd $SqlPassword

# Name maps (include UpdatedOn automatically)
$assetMap = @{}; foreach ($c in $assetDT.Columns.ColumnName) { $assetMap[$c] = (Sanitize-ColumnName $c) }
$fxMap    = @{}; foreach ($c in $fxDT.Columns.ColumnName)    { $fxMap[$c]    = (Sanitize-ColumnName $c) }

New-Table -ConnString $cs -Schema $Schema -TableName $TableAsset -NameMap $assetMap -SqlTypes $assetTypes
New-Table -ConnString $cs -Schema $Schema -TableName $TableFX    -NameMap $fxMap    -SqlTypes $fxTypes

# Ensure UpdatedOn exists even if tables pre-exist
Ensure-UpdatedOnColumn -ConnectionString $cs -Schema $Schema -TableName $TableAsset
Ensure-UpdatedOnColumn -ConnectionString $cs -Schema $Schema -TableName $TableFX

# ------- Bulk copy -------
BulkCopy -ConnString $cs -Schema $Schema -TableName $TableAsset -DataTable $assetDT -NameMap $assetMap
Write-Host "Loaded $($assetDT.Rows.Count) rows into $Schema.$TableAsset" -ForegroundColor Green

BulkCopy -ConnString $cs -Schema $Schema -TableName $TableFX -DataTable $fxDT -NameMap $fxMap
Write-Host "Loaded $($fxDT.Rows.Count) rows into $Schema.$TableFX" -ForegroundColor Green
