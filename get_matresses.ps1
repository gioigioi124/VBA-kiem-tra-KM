$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Open("c:\Users\Administrator\Desktop\km t7\danh sach hang hoa da ban.xlsx")
$worksheet = $workbook.Sheets.Item(1)
$lastRow = $worksheet.Cells.Item($worksheet.Rows.Count, 3).End(-4162).Row

$dict = @{}
for ($i = 5; $i -le $lastRow; $i++) {
    $tenHH = $worksheet.Cells.Item($i, 3).Text
    $maHH = $worksheet.Cells.Item($i, 4).Text
    if ($maHH -ne "" -and $tenHH -match "(?i)đệm|nệm|foam|mút|lò xo|bông") {
        $key = "$maHH | $tenHH"
        if (-not $dict.ContainsKey($key)) {
            $dict.Add($key, 1)
        }
    }
}

$dict.Keys | Out-File "c:\Users\Administrator\Desktop\km t7\matresses.txt" -Encoding utf8
$workbook.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
