param(
    # Either provide ExcelPath explicitly...
    [string] $ExcelPath,

    # ...or let the script pick today's latest file from this folder:
    [string] $Directory = "C:\Some\Folder\Where\Excel\Files\Are",
    [string] $Extension = "*.xlsx",

    # If set, ignore ExcelPath and always pick today's latest file
    [switch] $UseLatestToday,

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

# --------- Decide which Excel file to use ---------

if ($UseLatestToday -or [string]::IsNullOrWhiteSpace($ExcelPath)) {
    $today = (Get-Date).Date

    Write-Host "No ExcelPath provided or -UseLatestToday specified." -ForegroundColor Yellow
    Write-Host "Searching for today's '$Extension' files in: $Directory" -ForegroundColor Yellow

    if (-not (Test-Path -LiteralPath $Directory)) {
        throw "Directory not found: $Directory"
    }

    $latestFile = Get-ChildItem -LiteralPath $Directory -File -Filter $Extension -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime.Date -eq $today } |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1

    if (-not $latestFile) {
        throw "No $Extension files from TODAY found in: $Directory"
    }

    $ExcelPath = $latestFile.FullName
    Write-Host "Auto-selected latest file: $ExcelPath" -ForegroundColor Cyan
    Write-Host ("File LastWriteTime: {0}" -f $latestFile.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss")) -ForegroundColor Cyan
} else {
    Write-Host "Using provided ExcelPath: $ExcelPath" -ForegroundColor Cyan
}

# ------- Check Excel path -------
if (-not (Test-Path $ExcelPath)) {
    throw "Excel file not found: $ExcelPath"
}

Write-Host "--------------------------------------------------" -ForegroundColor Cyan
Write-Host "Bloomberg Data Load" -ForegroundColor Cyan
Write-Host "Excel     : $ExcelPath" -ForegroundColor Cyan
Write-Host "--------------------------------------------------" -ForegroundColor Cyan

# ... the rest of your existing code (Ensure-Module, SQL functions, Import-Excel, etc.) ...
