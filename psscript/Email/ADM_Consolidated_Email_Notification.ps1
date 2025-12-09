# ==============================
#  EMAIL CONFIGURATION
# ==============================
$EmailSettings = @{
    FromEmail   = "noreplay@eshci.com"
    UserName    = "noreply1@eshci.com"
    Password    = "mxqxoylazbsarluw"
    HostName    = "smtp.gmail.com"
    Port        = 587
    FromName    = "TradeBlotter"

    # 🔴 UPDATE RECIPIENT LIST
    Recipients = @("rajkumar@eshci.com")
}

# ==============================
#  LOGGING CONFIGURATION
# ==============================
$logDir = "C:\TradeBlotter\psscript\Logs"   # <- using 'Logs' exactly as requested

try {
    if (-not (Test-Path -LiteralPath $logDir)) {
        New-Item -Path $logDir -ItemType Directory -Force | Out-Null
    }
}
catch {
    Write-Host "ERROR: Unable to create or access log directory '$logDir'. $($_.Exception.Message)"
}

$logFile = Join-Path $logDir ("ADM_Ingestion_" + (Get-Date -Format "yyyyMMdd") + ".log")

function Write-Log {
    param([string]$Message)

    $timestamp = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    $entry = "$timestamp | $Message"

    Write-Host $entry

    try {
        Add-Content -Path $logFile -Value $entry
    }
    catch {
        Write-Host "ERROR: Failed to write to log file '$logFile'. $($_.Exception.Message)"
    }
}

Write-Log "=========== ADM INGESTION STARTED ==========="
Write-Log "Log file path: $logFile"

# ==============================
#  EMAIL FUNCTION
# ==============================
function Send-NotificationEmail {
    param(
        [string]$Subject,
        [string]$Body
    )

    try {
        $securePassword = ConvertTo-SecureString $EmailSettings.Password -AsPlainText -Force
        $cred = New-Object System.Management.Automation.PSCredential($EmailSettings.UserName, $securePassword)
        $fromAddress = "{0} <{1}>" -f $EmailSettings.FromName, $EmailSettings.FromEmail

        Send-MailMessage `
            -From $fromAddress `
            -To $EmailSettings.Recipients `
            -Subject $Subject `
            -Body $Body `
            -SmtpServer $EmailSettings.HostName `
            -Port $EmailSettings.Port `
            -UseSsl `
            -Credential $cred

        Write-Log "Email sent: $Subject"
    }
    catch {
        Write-Log "ERROR sending email: $($_.Exception.Message)"
    }
}

# ==============================
#  CONFIGURATION
# ==============================
$admFolder   = "C:\TradeBlotter\psscript\ADM"
$trnPattern  = "*.adatdtn.csv"
$posPattern  = "*.adatpos.csv"

$admTrnScript = "C:\TradeBlotter\psscript\ADM\ADM_TRN.ps1"
$admPosScript = "C:\TradeBlotter\psscript\ADM\ADM_POS.ps1"

$overallStatus = "Success"
$errorMessages = @()

# ==============================
#  HELPER: Get latest file
# ==============================
function Get-LatestFileByPattern {
    param (
        [string]$Folder,
        [string]$Pattern
    )

    if (-not (Test-Path -LiteralPath $Folder)) {
        Write-Log "ERROR: Folder not found: $Folder"
        return $null
    }

    $today = (Get-Date).Date

    # Today's files
    $todayFiles = Get-ChildItem -Path $Folder -Filter $Pattern -File |
                  Where-Object { $_.LastWriteTime.Date -eq $today } |
                  Sort-Object LastWriteTime -Descending

    if ($todayFiles.Count -gt 0) {
        return $todayFiles[0]
    }

    # Fallback: latest file at all
    $latest = Get-ChildItem -Path $Folder -Filter $Pattern -File |
              Sort-Object LastWriteTime -Descending |
              Select-Object -First 1

    return $latest
}

# ==============================
#  PICK LATEST TRN + POS FILES
# ==============================
$trnFile = Get-LatestFileByPattern -Folder $admFolder -Pattern $trnPattern
if (-not $trnFile) {
    $msg = "TRN file missing. Pattern '$trnPattern' not found in '$admFolder'"
    Write-Log $msg
    Send-NotificationEmail -Subject "ADM Ingestion FAILED – TRN Missing" -Body $msg
    Write-Log "=========== ADM INGESTION END (FAILED) ==========="
    exit 1
}

$posFile = Get-LatestFileByPattern -Folder $admFolder -Pattern $posPattern
if (-not $posFile) {
    $msg = "POS file missing. Pattern '$posPattern' not found in '$admFolder'"
    Write-Log $msg
    Send-NotificationEmail -Subject "ADM Ingestion FAILED – POS Missing" -Body $msg
    Write-Log "=========== ADM INGESTION END (FAILED) ==========="
    exit 1
}

$trnFullPath = $trnFile.FullName
$posFullPath = $posFile.FullName

Write-Log "TRN file selected: $trnFullPath  (LastWriteTime = $($trnFile.LastWriteTime))"
Write-Log "POS file selected: $posFullPath  (LastWriteTime = $($posFile.LastWriteTime))"
Write-Log "----------------------------------------"

# ==============================
#  RUN TRN SCRIPT
# ==============================
if (-not (Test-Path -LiteralPath $admTrnScript)) {
    $msg = "ADM_TRN script not found: $admTrnScript"
    Write-Log $msg
    Send-NotificationEmail -Subject "ADM Ingestion FAILED – TRN Script Missing" -Body $msg
    Write-Log "=========== ADM INGESTION END (FAILED) ==========="
    exit 1
}

Write-Log "Executing ADM_TRN.ps1..."
& $admTrnScript -csvPath $trnFullPath

if ($LASTEXITCODE -ne 0) {
    $err = "ADM_TRN.ps1 failed with exit code $LASTEXITCODE"
    Write-Log $err
    $overallStatus = "Failed"
    $errorMessages += $err
}
else {
    Write-Log "ADM_TRN.ps1 completed successfully."
}

Start-Sleep -Seconds 5

# ==============================
#  RUN POS SCRIPT
# ==============================
if (-not (Test-Path -LiteralPath $admPosScript)) {
    $msg = "ADM_POS script not found: $admPosScript"
    Write-Log $msg
    Send-NotificationEmail -Subject "ADM Ingestion FAILED – POS Script Missing" -Body $msg
    Write-Log "=========== ADM INGESTION END (FAILED) ==========="
    exit 1
}

Write-Log "Executing ADM_POS.ps1..."
& $admPosScript -csvPath $posFullPath

if ($LASTEXITCODE -ne 0) {
    $err = "ADM_POS.ps1 failed with exit code $LASTEXITCODE"
    Write-Log $err
    $overallStatus = "Failed"
    $errorMessages += $err
}
else {
    Write-Log "ADM_POS.ps1 completed successfully."
}

Write-Log "ADM ingestion workflow completed with status: $overallStatus"
Write-Log "----------------------------------------"

# ==============================
#  FINAL EMAIL
# ==============================
if ($overallStatus -eq "Success") {
    $subject = "ADM Ingestion SUCCESS"
    $body = @"
ADM ingestion completed successfully.

TRN file: $trnFullPath
POS file: $posFullPath

Log file: $logFile
Timestamp: $(Get-Date)
"@
}
else {
    $subject = "ADM Ingestion FAILED"
    $body = @"
ADM ingestion finished WITH ERRORS.

TRN file: $trnFullPath
POS file: $posFullPath

Errors:
$(($errorMessages -join "`r`n"))

Log file: $logFile
Timestamp: $(Get-Date)
"@
}

Send-NotificationEmail -Subject $subject -Body $body
Write-Log "=========== ADM INGESTION END ($overallStatus) ==========="

exit ($overallStatus -eq "Success" ? 0 : 1)
