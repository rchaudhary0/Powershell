# Convert legacy .XLS to .XLSX using Excel COM object
$inputPath  = "C:\psscript\RBC\SOM-99_VALXL_20250520.XLS"
$outputPath = "C:\psscript\RBC\SOM-99_VALXL_20250520.xlsx"

# Delete existing .xlsx file if it exists
if (Test-Path $outputPath) {
    Remove-Item $outputPath -Force
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Open($inputPath)
$workbook.SaveAs($outputPath, 51)   # 51 = xlOpenXMLWorkbook (.xlsx)
$workbook.Close($false)
$excel.Quit()