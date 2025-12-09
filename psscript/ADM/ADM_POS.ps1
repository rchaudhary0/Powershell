# Load-ADMPOS-WindowsAuth.ps1
# Configuration
#$csvPath      = "C:\TradeBlotter\psscript\ADM\2025-08-11.adatpos.csv"
#Run command .\ADM_TRN.ps1 -csvPath "C:\TradeBlotter\psscript\ADM\2025-08-11.adatdtn.csv"
param (
    [string]$csvPath #= "C:\TradeBlotter\psscript\ADM\2025-08-11.adatpos.csv"
)

# Validate input
if (-not (Test-Path $csvPath)) {
    Write-Host "ERROR: CSV file not found at path: $csvPath"
    exit 1
}
$logPath      = "C:\TradeBlotter\psscript\Logs\ADM_POS.log"
$tableName    = "src.POS_ADM_Staging"
$server    = "localhost"
$database  = "TradeBlotter_V2"
$username  = "Ezo_dbuser"
$password  = "Ezo098761234511"


# Column mapping: CSV → DB (UNCHANGED)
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
#"PSDSC1"="PSDSC1"
}


# Function: Log message
function Write-Log {
    param ([string]$message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $logPath -Value "$timestamp - $message"
}

# Step 1: Read and normalize header
Write-Log "Starting ingestion for $csvPath"
$rawHeader = (Get-Content $csvPath -First 1).Split(',')
$mappedHeader = @()
$processedRowCount = 0 # Initialize row counter

foreach ($col in $rawHeader) {
    if ($columnMap.ContainsKey($col)) {
        $mappedHeader += $columnMap[$col]
    } else {
        Write-Log "No mapping found for column: $col"
        throw "Missing column mapping for '$col'"
    }
} 

# Step 2: Clean 'Updated On' column and create the file to load
# This file will be the actual source for the bulk insert
$loadFile = "$($csvPath).cleaned.csv" 
Write-Log "Cleaning data and preparing load file: $loadFile"

# Read CSV, skip the header (FIRSTROW = 1 in bulk insert will handle the header being skipped)
# Then process each row (which are now just data rows)
Get-Content $csvPath | Select-Object -Skip 1 | ForEach-Object {
    $line = $_.Split(',')
    $processedRowCount++ # Increment counter for logging/reporting
    
    # NEW LOGIC: Iterate through ALL columns and remove surrounding quotes
    for ($i = 0; $i -lt $line.Count; $i++) {
        $cellValue = $line[$i].Trim()
        # Check if the value is enclosed in double quotes (e.g., "TRD QTY")
        if ($cellValue.StartsWith('"') -and $cellValue.EndsWith('"')) {
            # Remove the surrounding quotes
            $line[$i] = $cellValue.Trim('"')
        } else {
            # Keep the value as is (after trimming whitespace)
            $line[$i] = $cellValue
        }
    }
    # END NEW LOGIC

    # The logic assumes the 'Updated On' column is the 103rd column (index 102)
    if ($line.Count -ge 103) {
        $dateVal = $line[102] # $dateVal is already trimmed of quotes by the new logic above

        # Check for valid date format; replace with current time if invalid
        if ($dateVal -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$') {
            $line[102] = $dateVal
        } else {
            $line[102] = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            Write-Log "Row ${processedRowCount}: Invalid UpdatedOn '${dateVal}' replaced with GETDATE()"
        }

    } 
    # Rejoin the array elements with commas (to restore the CSV line)
	$line += (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $line -join ","

} | Set-Content $loadFile # <-- PIPE the result of ForEach-Object to Set-Content to save the cleaned data

# Step 3: Construct SQL BULK INSERT
$mappedHeaderString = ($mappedHeader -join ",")
$mappedHeaderString += ",UpdatedOn"

# Escape file path for SQL (using the cleaned file path)
# SQL Server requires single backslashes in the path to be escaped as double backslashes
$sqlPath = $loadFile -replace '\\', '\\\\'

# Build SQL bulk insert command as a multi-line string
# Before inserting, delete existing records from staging to avoid duplicates
$deleteQuery = "DELETE FROM $tableName"
Write-Log "Deleting existing records from $database.$tableName before bulk insert"
Invoke-Sqlcmd -Query $deleteQuery -ServerInstance $server -Database $database -UserName $username -Password $password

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
# Execute bulk insert
Write-Log "Executing bulk insert into $database.$tableName from $loadFile"
# FIX: Remove the problematic security parameter. 
# Invoke-Sqlcmd defaults to Windows Authentication when no credentials are provided.
Invoke-Sqlcmd -Query $bulkInsertQuery -ServerInstance $server -Database $database -UserName $username -Password $password
Write-Log "Executing bulk insert into $database.$tableName from $loadFile"
#Write-Log "Bulk insert completed for $tableName — ${processedRowCount} rows processed"

# Optional: Clean up temporary file
# Remove-Item $loadFile -Force
Remove-Item -Path $loadFile -Force
Write-Log "Cleaned file deleted: $loadFile"