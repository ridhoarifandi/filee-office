# Menguji hasil rakitan sebelum boleh dipakai. Berhenti dengan galat kalau ada yang tidak beres.
#   1. Uji mesin Office kita            harus lolos semua
#   2. Uji resmi Filee                  yang gagal diperiksa: kalau di kode resmi tanpa tambahan kita juga gagal, itu bukan karena kita
#   3. Convert contoh memakai hasil rakitan
#   4. Filee dibuka dan ditutup, dengan setelan terpisah dari milik pengguna
param([Parameter(Mandatory)][string]$Hasil, [switch]$HanyaContoh)
. (Join-Path $PSScriptRoot 'bersama.ps1')
$kerja = Join-Path $Akar 'uji\sementara'
if (Test-Path -LiteralPath $kerja) { Remove-Item -LiteralPath $kerja -Recurse -Force }
[void][IO.Directory]::CreateDirectory($kerja)

function Get-UjiGagal([string]$Trx) {
  if (-not (Test-Path -LiteralPath $Trx)) { throw "Hasil uji tidak ada: $Trx" }
  $x = New-Object Xml.XmlDocument; $x.Load($Trx)
  @($x.GetElementsByTagName('UnitTestResult') | Where-Object { $_.outcome -eq 'Failed' } | ForEach-Object { ($_.testName -split '\(')[0] } | Sort-Object -Unique)
}
function Start-Uji([string]$Proyek, [string]$Saring, [string]$Nama, [switch]$Lengkap) {
  $a = "test `"tests\$Proyek`" --no-build -c Release --results-directory `"$kerja\$Nama`" --logger `"trx;LogFileName=hasil.trx`" --blame-hang-timeout 5m"
  if ($Saring) { $a += " --filter `"$Saring`"" }
  if (-not $Lengkap) { $env:FILEE_UJI_CEPAT = '1' }   # tanpa FFmpeg, lihat tambahan\tests\...\UjiCepat.cs. Convert video diperiksa di bagian 3
  $p = Start-Process -FilePath $env:ComSpec -ArgumentList "/d /s /c `"dotnet $a > `"$FolderLog\uji-$Nama.txt`" 2>&1`"" -WorkingDirectory $Kode -WindowStyle Hidden -PassThru
  $env:FILEE_UJI_CEPAT = $null
  $null = $p.Handle
  try { $p.PriorityClass = 'BelowNormal' } catch {}
  $p
}
function Wait-Uji($P) {
  if (-not $P.WaitForExit(45 * 60000)) { & taskkill.exe /PID $P.Id /T /F | Out-Null; throw 'Uji tidak selesai dalam 45 menit' }
}

if (-not $HanyaContoh) {
  Write-Log 'Merakit uji'
  $proyek = 'Filee.Core.Tests', 'Filee.Engines.Tests', 'Filee.Cli.Tests'
  foreach ($p in $proyek) { Assert-Program "rakit-uji-$p" 'dotnet' @('build', "tests\$p", '-c', 'Release', '-m:8', '-nologo', '-v:q') }

  Write-Log 'Uji mesin Office'
  Wait-Uji (Start-Uji 'Filee.Engines.Tests' 'FullyQualifiedName~MicrosoftOfficeTests' 'office')
  $g = Get-UjiGagal "$kerja\office\hasil.trx"
  if ($g) { throw "Uji Office gagal: $($g -join ', ')" }

  Write-Log 'Uji resmi Filee'
  $jalan = @{}
  foreach ($p in $proyek) { $jalan[$p] = Start-Uji $p 'FullyQualifiedName!~MicrosoftOfficeTests' $p }
  $kenal = @([IO.File]::ReadAllLines((Join-Path $PSScriptRoot 'uji-dikenal.txt')) | Where-Object { $_ -and $_ -notmatch '^#' })
  $curiga = @{}
  foreach ($p in $proyek) {
    Wait-Uji $jalan[$p]
    $g = @(Get-UjiGagal "$kerja\$p\hasil.trx" | Where-Object { $kenal -notcontains $_ })
    if ($g) { $curiga[$p] = $g }
  }
  # Diulang sekali sendirian, dengan FFmpeg: uji yang peka waktu bisa gagal saat PC sibuk, dan sebagian memeriksa
  # pencarian program di PC, yang dimatikan mode cepat.
  foreach ($p in @($curiga.Keys)) {
    Write-Log "Diulang: $($curiga[$p] -join ', ')"
    Wait-Uji (Start-Uji $p (($curiga[$p] | ForEach-Object { "FullyQualifiedName~$_" }) -join '|') "$p-ulang" -Lengkap)
    $g = Get-UjiGagal "$kerja\$p-ulang\hasil.trx"
    if ($g) { $curiga[$p] = $g } else { $curiga.Remove($p) }
  }
  if ($curiga.Count) {
    Write-Log 'Masih gagal, dibandingkan dengan kode resmi tanpa tambahan kita'
    Assert-Program 'banding-kembalikan' 'git' @('checkout', '--force', '--', '.')
    Assert-Program 'banding-bersih' 'git' @('clean', '-fdq', 'src', 'tests')
    foreach ($p in @($curiga.Keys)) {
      Assert-Program "banding-$p" 'dotnet' @('build', "tests\$p", '-c', 'Release', '-m:8', '-nologo', '-v:q')
      Wait-Uji (Start-Uji $p (($curiga[$p] | ForEach-Object { "FullyQualifiedName~$_" }) -join '|') "$p-resmi" -Lengkap)
      $resmi = Get-UjiGagal "$kerja\$p-resmi\hasil.trx"
      $kita = @($curiga[$p] | Where-Object { $resmi -notcontains $_ })
      if ($kita) { throw "Gagal karena tambahan kita: $($kita -join ', ')" }
      Write-Log "Gagal juga di kode resmi, jadi bukan karena kita: $($resmi -join ', ')"
    }
  }
}

Write-Log 'Convert contoh'
$env:FILEE_DATA_DIR = "$kerja\data"
$env:FILEE_OFFICE = $null
$cli = Join-Path $Hasil 'filee-cli.exe'
$di = "$kerja\contoh"; [void][IO.Directory]::CreateDirectory($di)
[IO.File]::WriteAllText("$di\surat.txt", "Surat contoh`r`n`r`nIsi paragraf pertama.", $Utf8)
[IO.File]::WriteAllText("$di\nilai.csv", "Nama,Nilai`r`nBudi,90`r`nSiti,95`r`n", $Utf8)
Add-Type -AssemblyName System.Drawing
$g = New-Object Drawing.Bitmap 640, 400
$gr = [Drawing.Graphics]::FromImage($g); $gr.Clear([Drawing.Color]::Teal); $gr.FillEllipse([Drawing.Brushes]::Orange, 200, 100, 220, 200); $gr.Dispose()
$g.Save("$di\foto.png"); $g.Dispose()
Compress-Archive -LiteralPath "$di\surat.txt", "$di\foto.png" -DestinationPath "$di\arsip.zip"
$ff = Get-Command ffmpeg -ErrorAction SilentlyContinue
if ($ff) { Assert-Program 'contoh-buat-video' $ff.Source @('-v', 'error', '-y', '-f', 'lavfi', '-i', 'testsrc=d=2:s=320x240:r=15', '-f', 'lavfi', '-i', 'sine=d=2', '-pix_fmt', 'yuv420p', '-shortest', "$di\video.mp4") $di 3 }

# dari, ke, tanda awal berkas hasilnya
$PK = 'PK'; $OLE = [string][char]0xD0 + [char]0xCF
$urut = @(
  @('surat.txt', 'docx', $PK), @('surat.docx', 'pdf', '%PDF'), @('surat.docx', 'doc', $OLE), @('surat.pdf', 'pptx', $PK),
  @('nilai.csv', 'xlsx', $PK), @('nilai.xlsx', 'pdf', '%PDF'), @('nilai.xlsx', 'xls', $OLE), @('surat.pptx', 'ppt', $OLE), @('surat.pptx', 'odp', $PK),
  @('foto.png', 'jpg', ([string][char]0xFF + [char]0xD8)), @('foto.png', 'webp', 'RIFF'), @('foto.png', 'pdf', '%PDF'), @('arsip.zip', '7z', '7z')
)
if ($ff) { $urut += , @('video.mp4', 'mp3', ''); $urut += , @('video.mp4', 'gif', 'GIF8'); $urut += , @('video.mp4', 'webm', '') }
foreach ($u in $urut) {
  $dari, $ke, $tanda = $u
  $keluar = "$di\hasil-$([IO.Path]::GetExtension($dari).Substring(1))"
  $k = Invoke-Program "contoh-$([IO.Path]::GetExtension($dari).Substring(1))-$ke" $cli @('convert', "$di\$dari", '--to', $ke, '-o', $keluar, '--overwrite') $di 5
  $f = "$keluar\$([IO.Path]::GetFileNameWithoutExtension($dari)).$ke"
  if ($k -or -not (Test-Path -LiteralPath $f) -or (Get-Item -LiteralPath $f).Length -lt 100) { throw "Contoh $dari ke $ke gagal (kode $k)" }
  $b = [IO.File]::OpenRead($f); $awal = New-Object byte[] 4; [void]$b.Read($awal, 0, 4); $b.Dispose()
  if ($tanda -and -not ([Text.Encoding]::GetEncoding(28591).GetString($awal)).StartsWith($tanda, [StringComparison]::Ordinal)) { throw "Isi hasil $dari ke $ke bukan $ke" }
  if (-not (Test-Path -LiteralPath "$di\$([IO.Path]::GetFileNameWithoutExtension($dari)).$ke")) { Copy-Item -LiteralPath $f $di }
}
Write-Log "$($urut.Count) contoh berhasil"

Write-Log 'Membuka Filee'
$p = Start-Process -FilePath (Join-Path $Hasil 'Filee.exe') -ArgumentList '--background' -PassThru
Start-Sleep -Seconds 12
if ($p.HasExited) { throw "Filee tertutup sendiri saat dibuka (kode $($p.ExitCode))" }
Start-Process -FilePath (Join-Path $Hasil 'Filee.exe') -ArgumentList '--quit' -Wait
if (-not $p.WaitForExit(20000)) { $p.Kill(); throw 'Filee tidak mau ditutup' }
$env:FILEE_DATA_DIR = $null
Write-Log 'Semua uji lolos'
