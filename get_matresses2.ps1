$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Open("c:\Users\Administrator\Desktop\km t7\danh sach hang hoa da ban.xlsx")
$worksheet = $workbook.Sheets.Item(1)
$lastRow = $worksheet.Cells.Item($worksheet.Rows.Count, 1).End(-4162).Row

$dict = @{}
for ($i = 9; $i -le $lastRow; $i++) {
    $maHH = $worksheet.Cells.Item($i, 1).Text
    $tenHH = $worksheet.Cells.Item($i, 2).Text
    if ($maHH -ne "" -and $tenHH -match "(?i)đệm|nệm|foam|mút|lò xo|bông") {
        $prefix = $maHH.Substring(0, [math]::Min(2, $maHH.Length))
        $key = "$prefix | $tenHH"
        if (-not $dict.ContainsKey($key)) {
            $dict.Add($key, 1)
        }
    }
}

$dict.Keys | Sort-Object | Out-File "c:\Users\Administrator\Desktop\km t7\matresses2.txt" -Encoding utf8
$workbook.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
