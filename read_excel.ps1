$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open("C:\Users\Windows 11\Desktop\vtme_extension\planilha.xlsx")
$ws = $wb.Sheets.Item(1)
Write-Host "Sheet:" $ws.Name
$headers = @()
for ($j = 1; $j -le 12; $j++) {
    $headers += $ws.Cells(1, $j).Value2
}
Write-Host "Headers:" ($headers -join " | ")

$row2 = @()
for ($j = 1; $j -le 12; $j++) {
    $row2 += $ws.Cells(2, $j).Value2
}
Write-Host "Row 2:" ($row2 -join " | ")

$row3 = @()
for ($j = 1; $j -le 12; $j++) {
    $row3 += $ws.Cells(3, $j).Value2
}
Write-Host "Row 3:" ($row3 -join " | ")

$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
