# Launch IB Consolidated Script
Start-Job -ScriptBlock {
    & "C:\psscript\IB\IB_POS.ps1"
}

Start-Sleep -Seconds 2
Start-Job -ScriptBlock {
    & "C:\psscript\IB\IB_TRAN.ps1"
}