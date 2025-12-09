# ADM_TRN.ps1 - Load TRN_ADM file into src.TRN_ADM_Staging
# Usage:
#   .\ADM_TRN.ps1 -csvPath "C:\TradeBlotter\psscript\ADM\2025-08-11.adatdtn.csv"

param (
    [string]$csvPath
)

# Validate input
if (-not (Test-Path $csvPath)) {
    Write-Host "ERROR: CSV file not found at path: $csvPath"
    exit 1
}

$logPath   = "C:\TradeBlotter\psscript\Logs\ADMDTN.log"
$tableName = "src.TRN_ADM_Staging"
$server    = "localhost"
$database  = "TradeBlotter_V2"
$username  = "Ezo_dbuser"
$password  = "Ezo098761234511"

# Column mapping: CSV → DB
$columnMap = @{
    "PRECID"="RECID"
    "PFIRM"="FIRM"
    "POFFIC"="OFFICE"
    "PACCT"="ACCT"
    "PATYPE"="A-TYP"
    "PCUSIP"="CUSIP"
    "PCTYM"="YYYYMM"
    "PSBCUS"="PRMT DATE"
    "PSTYPE"="SEC TYPE"
    "PSUBTY"="PUT/CALL"
    "PSTYP2"="SEC TYPE 2"
    "PSTRIK"="STRIKE"
    "PEXPDT"="EXP DATE"
    "PTDATE"="TRD DATE"
    "PTPRIC"="TRD PRC"
    "PBS"="BUY/SELL"
    "PSPRED"="SPRD CODE"
    "PACNTY"="AC CNTRY"
    "PRR"="REG REP"
    "PQTY"="TRD QTY"
    "PSDSC1"="CONT DESC"
    "PSDSC2"="CONT DESC 2"
    "PMKVAL"="MKT VAL"
    "PYSTMV"="PREV MKT VAL"
    "PMULT"="MULT"
    "PSDATE"="SETL DATE"
    "PDELTA"="DELTA"
    "PLTDAT"="LST TRD DATE"
    "PPCNTY"="PROD CURR"
    "PEXCH"="EXCH"
    "PFC"="FUT COD"
    "PTYPE"="FUT/OPT"
    "PSYMBL"="SYMBL"
    "PPTYPE"="PRD TYPE"
    "PSUBEX"="SUB EX"
    "PMATDT"="MAT DATE"
    "PPRTPR"="PRNT PRC"
    "PBASIS"="BASIS"
    "PCLOSE"="CLS PRC"
    "PPRCDT"="PRC DATE"
    "PPRTCP"="PRNT CLS PRC"
    "PUNDCP"="UNDRLY CLS PRC"
    "PPRTUC"="PRNT UND CLS PRC"
    "PPRVCP"="PREV CLS PRC"
    "PCURSY"="PROD CURR SYM"
    "PCURCD"="PRD CURR CDE"

    # Missing in your previous version – now added:
    "PCMNT1"="CMNT1"
    "PCMNT2"="CMNT2"
    "PCMNT3"="CMNT3"
    "PRTHT"="RND/HLF TRN"
    "POC"="OPN/CLS"
    "PGIVIO"="GIV IN/OUT"
    "PGIVF#"="GIV FRM"
    "PCARD"="CARD"
    "PCOMM"="COMM"
    "PFEE1"="FEE1"
    "PFEE2"="FEE2"
    "PFEE3"="FEE3"
    "PFEE4"="FEE4"
    "PFEE5"="FEE5"
    "PFEE6"="FEE6"
    "PFEE7"="FEE7"
    "PFEE8"="FEE8"
    "PFEE9"="FEE9"
    "PGICHG"="GI/GO CHG"
    "PBKCHG"="BRKG"
    "POTHER"="OTHFEE"
    "PGROSS"="GROSS"
    "PNET"="NET"
    "PATCOM"="ATYP COMM"
    "PATFE1"="ATYP FEE1"
    "PBQTY"="BUY QTY"
    "PSQTY"="SELL QTY"
    "PTRACE"="TRACER ID"
    "PMVARN"="MKT VAR"
    "PUNDCN"="ISIN"
    "PCURAT"="A-TYP CURR"
    "PLOC"="LOC CD"
    "PCLASS"="AC CLS"
    "PTIME"="EXEC TIME"
    "PATFE2"="ATYP FEE2"
    "PATOTH"="ATYP OTHFEE"
    "PCALC"="COMM CALC"
    "PLEVEL"="LEVEL CDE"
    "PREFNO"="REF"
    "PCHIT"="LINK"
    "PTTYPE"="TRADE TYPE"
    "PBEXCH"="BLMBG EXCH"
    "PBCODE"="BLMBG CODE"
    "PBYELLOW"="BLMBG YELLOW"
    "PCREXCH"="COMP REUTER EXCH"
    "PCRUNDL"="COMP REUTER UNDER RIC"
    "PCRROOT"="COMP REUTER ROOT RIC"
    "PEREXCH"="ELECT REUTER EXCH"
    "PERUNDL"="ELECT REUTER UNDER RIC"
    "PERROOT"="ELECT ROOT RIC"
    "PBTICK"="BLMBG TICKER SYMB"
    "PBTICK2"="BLMBG TICKER SYMB W/YELLOW KEY"
    "PATFE3"="ATYP FEE3"
    "PATFE6"="ATYP FEE6"
    "PATGIV"="ATYP GI FEE"
    "PATBKG"="ATYP BKG"
}

# -------- Helper: Logging --------
function Write-Log {
    param ([string]$message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $logPath -Value "$timestamp - $message"
}

# -------- Helper: delete existing rows in TRN_ADM_Staging for PPRCDT dates --------
function Remove-ExistingAdmTrnRowsForPprcdt {
    param(
        [string]$Server,
        [string]$Database,
        [string]$TableName,
        [string]$CsvPath,
        [string[]]$RawHeader,
        [string]$Username,
        [string]$Password
    )

    # Find index of PPRCDT in the CSV header
    $pprcdtIndex = [array]::IndexOf($RawHeader, "PPRCDT")
    if ($pprcdtIndex -lt 0) {
        Write-Log "PPRCDT column not found in header; skipping delete of existing TRN rows."
        return
    }

    $dateList = @()

    # Read data rows (skip header) and collect dates from PPRCDT
    Get-Content $CsvPath | Select-Object -Skip 1 | ForEach-Object {
        if ($_ -eq $null -or $_.Trim() -eq "") { return }

        $cols = $_.Split(',')
        if ($cols.Count -le $pprcdtIndex) { return }

        $val = $cols[$pprcdtIndex].Trim()

        # Strip quotes if present
        if ($val.StartsWith('"') -and $val.EndsWith('"')) {
            $val = $val.Trim('"')
        }

        if ($val -eq "") { return }

        # Try casting to [datetime]; if it fails, skip
        $dt = $null
        try {
            $dt = [datetime]$val
        } catch {
            $dt = $null
        }

        if ($dt -ne $null) {
            # Use date-only
            $dateList += $dt.Date
        }
    }

    if (-not $dateList -or $dateList.Count -eq 0) {
        Write-Log "No valid PPRCDT dates found in TRN file; skipping delete of existing rows."
        return
    }

    $distinctDates = $dateList | Sort-Object -Unique

    $inLiterals = @()
    foreach ($d in $distinctDates) {
        $inLiterals += "'" + $d.ToString("yyyy-MM-dd") + "'"
    }

    if ($inLiterals.Count -eq 0) {
        Write-Log "No usable PPRCDT date values after cleaning; skipping delete of existing TRN rows."
        return
    }

    $inList = $inLiterals -join ","
    $sql    = "DELETE FROM $TableName WHERE [PPRCDT] IN ($inList);"

    Write-Log ("Deleting existing TRN rows from {0} for PPRCDT dates: {1}" -f $TableName, ($distinctDates | ForEach-Object { $_.ToString('yyyy-MM-dd') } -join ', '))

    Invoke-Sqlcmd -Query $sql -ServerInstance $Server -Database $Database -UserName $Username -Password $Password
}

# ---------- MAIN FLOW ----------

Write-Log "Starting ingestion for $csvPath"

# Step 1: Read and normalize header
$rawHeader = (Get-Content $csvPath -First 1).Split(',')
$mappedHeader = @()
$processedRowCount = 0

foreach ($col in $rawHeader) {
    if ($columnMap.ContainsKey($col)) {
        $mappedHeader += $columnMap[$col]
    } else {
        Write-Log "No mapping found for column: $col"
        throw "Missing column mapping for '$col'"
    }
}

# Step 1b: Delete existing TRN rows for PPRCDT dates present in this file
Remove-ExistingAdmTrnRowsForPprcdt `
    -Server $server `
    -Database $database `
    -TableName $tableName `
    -CsvPath $csvPath `
    -RawHeader $rawHeader `
    -Username $username `
    -Password $password

# Step 2: Clean 'Updated On' column and create the file to load
$loadFile = "$($csvPath).cleaned.csv"
Write-Log "Cleaning data and preparing load file: $loadFile"

Get-Content $csvPath | Select-Object -Skip 1 | ForEach-Object {
    $line = $_.Split(',')
    $processedRowCount++

    # Remove surrounding quotes from ALL columns (safe)
    for ($i = 0; $i -lt $line.Count; $i++) {
        $cellValue = $line[$i].Trim()
        if ($cellValue.StartsWith('"') -and $cellValue.EndsWith('"')) {
            $line[$i] = $cellValue.Trim('"')
        } else {
            $line[$i] = $cellValue
        }
    }

    # 'Updated On' assumed 103rd column (index 102), same pattern as POS
    if ($line.Count -ge 103) {
        $dateVal = $line[102]

        if ($dateVal -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$') {
            # keep as is
        } else {
            $line[102] = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            Write-Log "Row ${processedRowCount}: Invalid UpdatedOn '${dateVal}' replaced with current datetime"
        }
    }

    # Append UpdatedOn at end
    $line += (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')

    $line -join ","
} | Set-Content $loadFile

# Step 3: Construct SQL BULK INSERT
$mappedHeaderString = ($mappedHeader -join ",")
$mappedHeaderString += ",UpdatedOn"

$sqlPath = $loadFile -replace '\\', '\\\\'

$bulkInsertQuery = @"
BULK INSERT $tableName
FROM '$sqlPath'
WITH (
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIRSTROW = 1,
    CODEPAGE = '65001'
)
"@

Write-Log "Executing bulk insert into $database.$tableName from $loadFile"
Invoke-Sqlcmd -Query $bulkInsertQuery -ServerInstance $server -Database $database -UserName $username -Password $password
Write-Log ("Bulk insert completed for {0} - {1} data rows processed" -f $tableName, $processedRowCount)

Remove-Item -Path $loadFile -Force
Write-Log "Cleaned file deleted: $loadFile"
Write-Log "Ingestion finished for $csvPath"
