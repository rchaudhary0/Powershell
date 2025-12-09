# Launch IB Consolidated Script
Start-Job -ScriptBlock {
    & "C:\psscript\IB\IB_CASH_TRN.ps1"
}

#Start-Sleep -Seconds 2
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_CASH.ps1"
#}

#Start-Sleep -Seconds 2
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_DIV.ps1"
#}

#Start-Sleep -Seconds 2
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_FX.ps1"
#}

#Start-Sleep -Seconds 2
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_INT_ACCR.ps1"
#}

#Start-Sleep -Seconds 2 
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_INT.ps1"
#}

Start-Sleep -Seconds 2
Start-Job -ScriptBlock {
    & "C:\psscript\IB\IB_POS.ps1"
}

#Start-Sleep -Seconds 2
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_SEC.ps1"
#}

#Start-Sleep -Seconds 2
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_SOF.ps1"
#}

#Start-Sleep -Seconds 2
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_TRAN.ps1"
#}

#Start-Sleep -Seconds 2
#Start-Job -ScriptBlock {
#    & "C:\psscript\IB\IB_TRNF.ps1"
#}