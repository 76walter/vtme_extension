$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open("C:\Users\Windows 11\Desktop\vtme_extension\planilha.xlsx")

foreach ($sheet in $wb.Sheets) {
    Write-Host "`n=== Aba:" $sheet.Name "==="
    # Show first row (headers)
    $headers = @()
    for ($j = 1; $j -le 15; $j++) {
        $val = $sheet.Cells(1, $j).Value2
        if ($val -ne $null) { $headers += "Col$j=$val" }
    }
    Write-Host "Cabeçalhos:" ($headers -join " | ")
    
    # Show row 2
    $row2 = @()
    for ($j = 1; $j -le 10; $j++) {
        $val = $sheet.Cells(2, $j).Value2
        $row2 += "[$val]"
    }
    Write-Host "Linha 2:" ($row2 -join " ")
}

$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
