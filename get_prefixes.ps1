$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Open("c:\Users\Administrator\Desktop\km t7\danh sach hang hoa da ban.xlsx")
$worksheet = $workbook.Sheets.Item(1)
$lastRow = $worksheet.Cells.Item($worksheet.Rows.Count, 2).End(-4162).Row

$dict = @{}
for ($i = 9; $i -le $lastRow; $i++) {
    $val = $worksheet.Cells.Item($i, 1).Value2
    $tenHH = $worksheet.Cells.Item($i, 2).Text
    if ($val -ne $null -and $tenHH -match "(?i)đệm|nệm|foam|mút|lò xo|mix") {
        $maHH = [string]$val
        if ($maHH.Length -ge 2) {
            $prefix = $maHH.Substring(0, 2)
            if (-not $dict.ContainsKey($prefix)) {
                $dict.Add($prefix, $tenHH)
                Write-Host "$prefix | $tenHH"
            }
        }
    }
}
$workbook.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
