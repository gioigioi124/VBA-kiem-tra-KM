$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Open("c:\Users\Administrator\Desktop\km t7\danh sach hang hoa da ban.xlsx")
$worksheet = $workbook.Sheets.Item(1)
$lastRow = $worksheet.Cells.Item($worksheet.Rows.Count, 2).End(-4162).Row

for ($i = 9; $i -le 1000; $i++) {
    $maHH = $worksheet.Cells.Item($i, 1).Text
    $tenHH = $worksheet.Cells.Item($i, 2).Text
    if ($tenHH -match "(?i)đệm bông|đệm mix|đệm foam|đệm lò xo") {
        Write-Host "$maHH | $tenHH"
    }
}
$workbook.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
