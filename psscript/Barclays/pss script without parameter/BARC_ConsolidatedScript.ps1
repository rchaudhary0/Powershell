# Launch RBC_TRN.ps1
Unblock-File -Path "C:\psscript\Barclays\BARC_TRN.ps1"
#Start-Job -ScriptBlock {
    & "C:\psscript\Barclays\BARC_TRN.ps1"
#}

# Run RBC_POS_SrcConvert.ps1 synchronously
#& "C:\psscript\RBC\RBC_POS_SrcConvert.ps1"

# Wait briefly to ensure file conversion completes
Start-Sleep -Seconds 5
Unblock-File -Path "C:\psscript\Barclays\BARC_POS.ps1"
# Launch RBC_POS.ps1 with error capture
#Start-Job -ScriptBlock {
#    try {
        & "C:\psscript\Barclays\BARC_POS.ps1"
#    } catch {
#        Write-Output "RBC_POS.ps1 failed: $_"
#    }
#}