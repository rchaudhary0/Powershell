# ============================
# CONFIG: Folders & File Logic
# ============================

# Folder where the CSV files are stored
$inputFolder   = "E:\Blotters\Working Updates"

# Folder where the transposed Excel files will be stored
$outputFolder  = "E:\Blotters\Working Updates\Transpose"

# Ensure output folder exists
if (-not (Test-Path -LiteralPath $outputFolder)) {
    New-Item -Path $outputFolder -ItemType Directory -Force | Out-Null
}

# ============================
# PICK LATEST *Activity*.CSV FILE
# ============================

$latestCsvFile = Get-ChildItem -Path $inputFolder -Filter "*Activity*.csv" -File |
                 Sort-Object LastWriteTime -Descending |
                 Select-Object -First 1

if (-not $latestCsvFile) {
    Write-Host "ERROR: No Activity CSV files found in '$inputFolder'."
    exit 1
}

# Build full paths
$tempCsv     = $latestCsvFile.FullName
$baseName    = [System.IO.Path]::GetFileNameWithoutExtension($latestCsvFile.Name)
$outputXlsx  = Join-Path $outputFolder ($baseName + ".xlsx")

Write-Host "Latest Activity CSV selected: $tempCsv"
Write-Host "Output Excel file will be: $outputXlsx"

# ============================
# ImportExcel Module Handling
# ============================

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}
Import-Module ImportExcel -ErrorAction Stop

# ============================
# Transformation Logic
# ============================

# Read CSV without headers (dummy Col1..Col500)
$csvContent = Import-Csv -Path $tempCsv -Header (1..500 | ForEach-Object {"Col$_"}) -Delimiter ','

$inBlock = $false
$currentBlock   = @()
$blocksBySheet  = @{}
$headersBySheet = @{}
$headerRow = $null
$bosRow    = $null
$skipNextAsHeader = $false

foreach ($row in $csvContent) {

    # Skip rows until first BOS
    if (-not $inBlock -and $row.Col1 -ne 'BOS') { continue }

    # Start of a block
    if ($row.Col1 -eq 'BOS') {
        $inBlock = $true
        $currentBlock = @()
        $bosRow = $row
        $skipNextAsHeader = $true
        continue
    }

    # First row after BOS is header row
    if ($skipNextAsHeader) {
        $headerRow = $row
        $skipNextAsHeader = $false

        # Get real header names until first empty column
        $realColumns = @()
        $i = 1
        while ($true) {
            $colValue = $headerRow."Col$i"
            if ($null -eq $colValue -or [string]::IsNullOrWhiteSpace($colValue)) { break }
            $realColumns += $colValue
            $i++
        }

        # Ensure uniqueness of header names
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
        continue
    }

    # End of a block
    if ($row.Col1 -eq 'EOS' -and $inBlock) {

        # Determine sheet name from BOS row
        $sheetName = $bosRow.Col3
        if ([string]::IsNullOrWhiteSpace($sheetName)) {
            $sheetName = "Block$($blocksBySheet.Count + 1)"
        }
        # Remove invalid Excel sheet chars
        $sheetName = $sheetName -replace '[\\\/\*\[\]\:\?]', ''

        # Store headers for this sheet (only once)
        if (-not $headersBySheet.ContainsKey($sheetName)) {
            $headersBySheet[$sheetName] = $headers
        }

        $sheetHeaders = $headersBySheet[$sheetName]
        $headerCount  = $sheetHeaders.Count

        # Convert current block rows to objects
        $dataObjects = New-Object System.Collections.Generic.List[object]

        foreach ($r in $currentBlock) {
            $props = [ordered]@{}
            for ($i = 0; $i -lt $headerCount; $i++) {
                $colName = $sheetHeaders[$i]
                $value   = $r."Col$($i+1)"
                $props[$colName] = $value
            }
            $dataObjects.Add([pscustomobject]$props)
        }

        # If block has no rows, keep one empty row to preserve headers
        if ($dataObjects.Count -eq 0) {
            $props = [ordered]@{}
            foreach ($h in $sheetHeaders) { $props[$h] = $null }
            $dataObjects.Add([pscustomobject]$props)
        }

        # Add to sheet collection
        if ($blocksBySheet.ContainsKey($sheetName)) {
            foreach ($obj in $dataObjects) {
                $blocksBySheet[$sheetName].Add($obj)
            }
        } else {
            $blocksBySheet[$sheetName] = $dataObjects
        }

        # Reset for next block
        $inBlock      = $false
        $currentBlock = @()
        $headerRow    = $null
        $bosRow       = $null
        $headers      = $null
        continue
    }

    # Add row to current block
    if ($inBlock) {
        $currentBlock += $row
    }
}

# ============================
# Export combined data to Excel
# ============================

foreach ($sheetName in $blocksBySheet.Keys) {
    $dataObjects = $blocksBySheet[$sheetName]
    $appendFlag  = Test-Path $outputXlsx

    $dataObjects | Export-Excel -Path $outputXlsx `
                                -WorksheetName $sheetName `
                                -AutoSize `
                                -Append:$appendFlag `
                                -NoNumberConversion @()
}

Write-Host "Export completed: $outputXlsx"
