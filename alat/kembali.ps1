# Kembali ke versi sebelumnya. Versi yang ditinggalkan tidak dipasang lagi oleh update, sampai ada rilis yang lebih baru.
. (Join-Path $PSScriptRoot 'bersama.ps1')
$s = Read-Status
$sekarang = Get-NamaAktif
if (-not $s.sebelumnya -or -not (Test-Path -LiteralPath (Join-Path $FolderVersi $s.sebelumnya))) { Write-Host 'Belum ada versi lama yang tersimpan.' -ForegroundColor Yellow; exit 1 }
$ke = $s.sebelumnya
Write-Host "Mengganti Filee $sekarang ke $ke ..."
& (Join-Path $PSScriptRoot 'ganti.ps1') -Nama $ke -TungguMenit 5
$s = Read-Status
if ([version](($ke -split '-')[0]) -lt [version](($sekarang -split '-')[0])) { $s.dilewati = @(@($s.dilewati) + "v$(($sekarang -split '-')[0])" | Select-Object -Unique) }
Save-Status $s
Write-Host "Selesai. Filee yang dipakai sekarang: $ke" -ForegroundColor Green
