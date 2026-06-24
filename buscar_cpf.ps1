$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open("C:\Users\Windows 11\Desktop\vtme_extension\planilha.xlsx")

$cpfBusca = "00280192290"  # 002.801.922-90 sem formatação
$encontrado = $false

foreach ($sheet in $wb.Sheets) {
    Write-Host "=== Aba:" $sheet.Name "==="
    $lastRow = $sheet.UsedRange.Rows.Count
    Write-Host "Total de linhas:" $lastRow
    
    for ($i = 1; $i -le $lastRow; $i++) {
        $cpfCell = $sheet.Cells($i, 1).Value2
        if ($cpfCell -ne $null) {
            $cpfLimpo = ($cpfCell -replace '[^0-9]', '').PadLeft(11, '0')
            if ($cpfLimpo -eq $cpfBusca) {
                Write-Host "ENCONTRADO na linha $i!"
                Write-Host "CPF célula:" $cpfCell
                Write-Host "Col G (Vencimento):" $sheet.Cells($i, 7).Value2
                Write-Host "Col H (Valor):" $sheet.Cells($i, 8).Value2
                $encontrado = $true
            }
        }
    }
}

if (-not $encontrado) {
    Write-Host "CPF 002.801.922-90 NAO ENCONTRADO em nenhuma aba!"
}

$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
