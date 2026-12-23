$ErrorActionPreference = 'Stop'
$src = 'C:\Users\Asus\Downloads\Formulir tanpa judul (Jawaban).xlsx'
$dst = 'C:\Users\Asus\Downloads\Formulir tanpa judul (Jawaban) - Revisi.xlsx'
Remove-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue

function Letter([int]$number) {
    $text = ''
    while ($number -gt 0) {
        $number--
        $text = [char](65 + ($number % 26)) + $text
        $number = [math]::Floor($number / 26)
    }
    return $text
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($src)
$raw = $wb.Sheets.Item(1)
$raw.Name = 'Data Mentah'
$nrow = $raw.UsedRange.Rows.Count
$ncol = $raw.UsedRange.Columns.Count
$lastCol = Letter $ncol

$headers = @()
$col = @{}
for ($c = 1; $c -le $ncol; $c++) {
    $h = [string]$raw.Cells.Item(1, $c).Text
    $headers += $h
    $col[$h] = $c
}

$rows = @()
for ($r = 2; $r -le $nrow; $r++) {
    $rowData = @{}
    for ($c = 1; $c -le $ncol; $c++) {
        $rowData[$headers[$c - 1]] = $raw.Cells.Item($r, $c).Value2
    }
    $rows += $rowData
}

function CountKey($header) {
    $counts = @{}
    foreach ($row in $rows) {
        $v = [string]$row[$header]
        if ($v) {
            if ($counts.ContainsKey($v)) { $counts[$v]++ } else { $counts[$v] = 1 }
        }
    }
    $result = @()
    foreach ($k in $counts.Keys) {
        $result += [pscustomobject]@{ Name = $k; Value = $counts[$k] }
    }
    return $result
}

$statusHeader = 'Apa status Anda saat ini?'
$freqHeader = 'Seberapa sering Anda membeli atau mencari informasi tentang green beans?'
$interestHeader = $headers | Where-Object { $_ -like '*tertarik menggunakan BEANFIND*' } | Select-Object -First 1
$featureHeader = $headers | Where-Object { $_ -like '*Fitur apa yang paling bermanfaat*' } | Select-Object -First 1
$issueHeader = $headers | Where-Object { $_ -like '*kendala ketika menggunakan*' } | Select-Object -First 1
$satHeader = $headers | Where-Object { $_ -like 'Secara keseluruhan*puas*' } | Select-Object -First 1
$npsHeader = $headers | Where-Object { $_ -like '*kemungkinan Anda merekomendasikan*' } | Select-Object -First 1

$summary = $wb.Worksheets.Add()
$summary.Move([System.Reflection.Missing]::Value, $raw)
$summary.Name = 'Ringkasan'
$summary.Tab.Color = 5287936
$summary.Range('A1:H1').Merge()
$summary.Range('A1').Value2 = 'RINGKASAN HASIL SURVEI BEANFIND'
$summary.Range('A1').Font.Size = 18
$summary.Range('A1').Font.Bold = $true
$summary.Range('A1').Font.Color = 5287936
$summary.Range('A2:H2').Merge()
$summary.Range('A2').Value2 = 'Revisi dan analisis ringkas dari workbook jawaban Google Form'
$summary.Range('A2').Font.Italic = $true
$summary.Range('A2').Font.Color = 6858605

$sc = Letter $col[$satHeader]
$nc = Letter $col[$npsHeader]
$ic = Letter $col[$interestHeader]
$summary.Range('A4').Value2 = 'Responden'
$summary.Range('A5').Value2 = "=COUNTA('Data Mentah'!A2:A$nrow)"
$summary.Range('C4').Value2 = 'Rata-rata kepuasan'
$summary.Range('C5').Value2 = "=AVERAGE('Data Mentah'!${sc}2:${sc}${nrow})"
$summary.Range('E4').Value2 = 'Rata-rata rekomendasi'
$summary.Range('E5').Value2 = "=AVERAGE('Data Mentah'!${nc}2:${nc}${nrow})"
$summary.Range('G4').Value2 = 'Minat tertarik/sangat tertarik'
$summary.Range('G5').Value2 = "=COUNTIF('Data Mentah'!${ic}2:${ic}${nrow},""Tertarik"")+COUNTIF('Data Mentah'!${ic}2:${ic}${nrow},""Sangat tertarik"")"

foreach ($rng in @('A4','C4','E4','G4')) {
    $summary.Range($rng).Font.Bold = $true
    $summary.Range($rng).Font.Color = 6858605
}
foreach ($rng in @('A5','C5','E5','G5')) {
    $summary.Range($rng).Font.Size = 18
    $summary.Range($rng).Font.Bold = $true
    $summary.Range($rng).Font.Color = 5287936
}

$summary.Range('A8').Value2 = 'Status responden'
$summary.Range('B8').Value2 = 'Jumlah'
$summary.Range('D8').Value2 = 'Frekuensi penggunaan'
$summary.Range('E8').Value2 = 'Jumlah'
$summary.Range('G8').Value2 = 'Minat layanan penuh'
$summary.Range('H8').Value2 = 'Jumlah'
foreach ($rng in @('A8:B8','D8:E8','G8:H8')) {
    $summary.Range($rng).Font.Bold = $true
    $summary.Range($rng).Interior.Color = 0xE8EEE4
}

$rr = 9
foreach ($e in (CountKey $statusHeader | Sort-Object Name)) {
    $summary.Cells.Item($rr,1).Value2 = [string]$e.Name
    $summary.Cells.Item($rr,2).Value2 = [int]$e.Value
    $rr++
}
$rr = 9
foreach ($e in (CountKey $freqHeader | Sort-Object Name)) {
    $summary.Cells.Item($rr,4).Value2 = [string]$e.Name
    $summary.Cells.Item($rr,5).Value2 = [int]$e.Value
    $rr++
}
$rr = 9
foreach ($e in (CountKey $interestHeader | Sort-Object Name)) {
    $summary.Cells.Item($rr,7).Value2 = [string]$e.Name
    $summary.Cells.Item($rr,8).Value2 = [int]$e.Value
    $rr++
}

$summary.Range('A17').Value2 = 'Fitur paling bermanfaat'
$summary.Range('B17').Value2 = 'Jumlah'
$summary.Range('D17').Value2 = 'Jenis kendala'
$summary.Range('E17').Value2 = 'Jumlah'
foreach ($rng in @('A17:B17','D17:E17')) {
    $summary.Range($rng).Font.Bold = $true
    $summary.Range($rng).Interior.Color = 0xE8EEE4
}

$features = @{}
foreach ($row in $rows) {
    foreach ($v in ([string]$row[$featureHeader] -split ',\s*')) {
        if ($v) {
            if ($features.ContainsKey($v)) { $features[$v]++ } else { $features[$v] = 1 }
        }
    }
}
$featureList = @()
foreach ($k in $features.Keys) {
    $featureList += [pscustomobject]@{ Name = $k; Value = $features[$k] }
}
$rr = 18
foreach ($e in ($featureList | Sort-Object Value -Descending | Select-Object -First 8)) {
    $summary.Cells.Item($rr,1).Value2 = [string]$e.Name
    $summary.Cells.Item($rr,2).Value2 = [int]$e.Value
    $rr++
}
$rr = 18
foreach ($e in (CountKey $issueHeader | Sort-Object Value -Descending)) {
    $summary.Cells.Item($rr,4).Value2 = [string]$e.Name
    $summary.Cells.Item($rr,5).Value2 = [int]$e.Value
    $rr++
}

$summary.Columns.Item('A:H').EntireColumn.ColumnWidth = 22
$summary.Range('A1:H30').RowHeight = 20
$summary.Range('A1:H1').RowHeight = 32
$summary.Range('A2:H2').RowHeight = 24
$summary.Range('A1:H30').Borders.LineStyle = 1
$summary.Range('A1:H30').VerticalAlignment = -4108

$raw.Activate()
$raw.Range("A1:${lastCol}${nrow}").AutoFilter() | Out-Null
$raw.Range("A1:${lastCol}1").Font.Bold = $true
$raw.Range("A1:${lastCol}1").Font.Color = 0xFFFFFF
$raw.Range("A1:${lastCol}1").Interior.Color = 5287936
$raw.Rows.Item(1).RowHeight = 44
$raw.Rows.Item(1).WrapText = $true
$raw.Columns.Item(1).ColumnWidth = 8
$raw.Columns.Item(2).ColumnWidth = 22
for ($c = 3; $c -le $ncol; $c++) {
    $raw.Columns.Item($c).ColumnWidth = 24
}
$raw.Range("A1:${lastCol}${nrow}").Borders.LineStyle = 1
$raw.Range('A2').Select()
$excel.ActiveWindow.FreezePanes = $true

$recs = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $summary)
$recs.Name = 'Rekomendasi'
$recs.Tab.Color = 1895904
$recs.Range('A1:F1').Merge()
$recs.Range('A1').Value2 = 'REKOMENDASI REVISI BEANFIND'
$recs.Range('A1').Font.Size = 18
$recs.Range('A1').Font.Bold = $true
$recs.Range('A1').Font.Color = 5287936
$recs.Range('A3:F3').Value2 = @('Prioritas','Temuan utama','Implikasi','Tindakan revisi','Pemeriksaan lanjutan','Status')
$recs.Range('A3:F3').Font.Bold = $true
$recs.Range('A3:F3').Interior.Color = 0xE8EEE4

$recRows = @(
@(1,'Navigasi dan tujuan menu masih membingungkan sebagian pengguna','Istilah dan pembedaannya belum jelas','Tambah label eksplisit, breadcrumb, dan bedakan Discover dari homepage','Uji 5 pengguna mencari green beans','Belum dimulai'),
@(2,'Pengalaman perangkat belum konsisten','Ada keluhan tampilan dan kontras','Audit responsive, tingkatkan kontras, perbesar target sentuh','Uji mobile 360-430 px','Belum dimulai'),
@(3,'Cakupan origin dan produk perlu diperluas','Diminta North Sumatra dan referensi produk lebih luas','Tambah origin, varietas, dan perbarui data stok','Cek kelengkapan katalog supplier','Belum dimulai'),
@(4,'Informasi perlu disajikan lebih sederhana','Ada risiko overload meski data dinilai lengkap','Gunakan ringkasan, accordion, dan bahasa mudah','Test card sorting detail produk','Belum dimulai'),
@(5,'Rekomendasi perlu lebih relevan','Fitur rekomendasi banyak dipilih','Tampilkan alasan match dan buktikan dengan taste profile','A/B test ranking rekomendasi','Belum dimulai'),
@(6,'Pengguna baru membutuhkan bantuan tanpa pengetahuan kopi','Permintaan AI search muncul','Tambah pencarian AI dengan pertanyaan sederhana dan pilihan bahasa','Uji skenario pemula vs barista','Belum dimulai'),
@(7,'Kepercayaan supplier perlu ditingkatkan','Permintaan platform sebagai pihak ketiga muncul','Tambah verifikasi supplier, status ketersediaan, dan penawaran tertata','Validasi melalui wawancara','Belum dimulai'),
@(8,'Pilihan bahasa dibutuhkan','Pengguna meminta opsi bahasa','Perkuat konsistensi Bahasa Indonesia/English','Uji istilah seluruh halaman','Sedang dipertimbangkan')
)
$r = 4
foreach ($rec in $recRows) {
    for ($c = 1; $c -le 6; $c++) {
        $recs.Cells.Item($r,$c).Value2 = [string]$rec[$c-1]
    }
    $r++
}
$recs.Columns.Item('A').ColumnWidth = 10
$recs.Columns.Item('B').ColumnWidth = 32
$recs.Columns.Item('C').ColumnWidth = 38
$recs.Columns.Item('D').ColumnWidth = 42
$recs.Columns.Item('E').ColumnWidth = 34
$recs.Columns.Item('F').ColumnWidth = 20
$recs.Range('A3:F11').Borders.LineStyle = 1
$recs.Range('A3:F11').WrapText = $true
$recs.Range('A3:F11').VerticalAlignment = -4108
$recs.Rows.Item('3:11').RowHeight = 44
$recs.Range('A1:F1').HorizontalAlignment = -4108

$summary.Activate()
$summary.Range('A1').Select()
$excel.ActiveWindow.FreezePanes = $false
$wb.SaveAs($dst,51)
$wb.Close($false)
$excel.Quit()
[Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
Write-Output $dst
