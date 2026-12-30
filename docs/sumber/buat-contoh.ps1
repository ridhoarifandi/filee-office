# Membuat dokumen contoh untuk perbandingan di README. Semua isinya karangan.
param([Parameter(Mandatory)][string]$Ke)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$warna = '#4f8ff0', '#ee7a4d', '#3fb27a', '#f3b755'
$barang = @(@('Kursi lipat', 'Rangka baja, dudukan kain', 185000, 24), @('Lampu meja', 'LED 7 watt, tiga warna', 96000, 41), @('Rak dinding', 'Kayu pinus, dua susun', 142000, 17), @('Jam dinding', 'Diameter 30 cm, senyap', 78000, 35))
for ($i = 0; $i -lt 4; $i++) {
  $b = New-Object Drawing.Bitmap 240, 160; $g = [Drawing.Graphics]::FromImage($b); $g.SmoothingMode = 'AntiAlias'; $g.Clear([Drawing.Color]::FromArgb(244, 242, 250))
  $k = New-Object Drawing.SolidBrush ([Drawing.ColorTranslator]::FromHtml($warna[$i])); $p = New-Object Drawing.Pen $k.Color, 10
  switch ($i) {
    0 { $g.FillRectangle($k, 75, 78, 90, 14); $g.FillRectangle($k, 75, 22, 12, 60); $g.DrawLine($p, 84, 90, 70, 142); $g.DrawLine($p, 156, 90, 170, 142) }
    1 { $g.FillPie($k, 70, 24, 100, 100, 180, 180); $g.DrawLine($p, 120, 74, 120, 130); $g.FillRectangle($k, 85, 128, 70, 12) }
    2 { $g.FillRectangle($k, 40, 56, 160, 12); $g.FillRectangle($k, 40, 116, 160, 12); $g.FillRectangle($k, 62, 26, 18, 30); $g.FillRectangle($k, 86, 18, 18, 38); $g.FillEllipse($k, 140, 84, 32, 32) }
    3 { $g.DrawEllipse($p, 66, 26, 108, 108); $g.DrawLine($p, 120, 80, 120, 48); $g.DrawLine($p, 120, 80, 144, 92) }
  }
  $g.Dispose(); $b.Save("$Ke\g$i.png"); $b.Dispose()
}
$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false
$w = $x.Workbooks.Add(); $s = $w.Worksheets.Item(1); $s.Name = 'Katalog'
$s.Range('A1:E1').Merge(); $s.Range('A1').Value2 = 'Katalog barang, toko contoh'; $s.Range('A1').Font.Size = 20; $s.Range('A1').Font.Bold = $true
$s.Range('A2:E2').Merge(); $s.Range('A2').Value2 = 'Harga per satuan, sudah termasuk pajak'; $s.Range('A2').Font.Color = 0x777777
$kol = 'Gambar', 'Barang', 'Keterangan', 'Harga', 'Stok'; for ($i = 0; $i -lt 5; $i++) { $s.Cells.Item(4, $i + 1).Value2 = [string]$kol[$i] }
$lebar = 20, 17, 30, 14, 8; for ($i = 0; $i -lt 5; $i++) { $s.Columns.Item($i + 1).ColumnWidth = [double]$lebar[$i] }
$s.Range('A4:E4').Interior.Color = 0x3a1f21; $s.Range('A4:E4').Font.Color = 0xffffff; $s.Range('A4:E4').Font.Bold = $true
for ($i = 0; $i -lt 4; $i++) {
  $r = 5 + $i; $s.Rows.Item($r).RowHeight = 78
  for ($j = 0; $j -lt 4; $j++) { $isi = $barang[$i][$j]; if ($isi -is [int]) { $s.Cells.Item($r, $j + 2).Value2 = [double]$isi } else { $s.Cells.Item($r, $j + 2).Value2 = [string]$isi } }
  $c = $s.Cells.Item($r, 1); [void]$s.Shapes.AddPicture("$Ke\g$i.png", 0, -1, $c.Left + 4, $c.Top + 4, 105, 70)
}
$s.Range('D5:D8').NumberFormat = '"Rp" #.##0'; $s.Range('A4:E8').VerticalAlignment = -4108; $s.Range('A4:E8').Borders.Color = 0xcccccc
$s.PageSetup.Zoom = $false; $s.PageSetup.FitToPagesWide = 1; $s.PageSetup.FitToPagesTall = 1
$w.SaveAs("$Ke\katalog.xlsx", 51); $w.Close($false); $x.Quit()
