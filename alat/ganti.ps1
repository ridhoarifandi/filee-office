# Memakai versi lain yang sudah ada di folder versi. Filee ditutup saat tidak sibuk, lalu dibuka lagi kalau tadi menyala.
param([Parameter(Mandatory)][string]$Nama, [int]$TungguMenit = 120)
. (Join-Path $PSScriptRoot 'bersama.ps1')
$lama = Get-NamaAktif
if ($lama -eq $Nama) { Write-Log "Versi $Nama sudah dipakai"; return }
if (-not (Test-Path -LiteralPath (Join-Path $FolderVersi "$Nama\Filee.exe"))) { throw "Versi $Nama tidak ada" }
$batas = (Get-Date).AddMinutes($TungguMenit)
while (Test-Sibuk) {
  if ((Get-Date) -gt $batas) { throw 'Filee sibuk terus, versi baru belum bisa dipasang' }
  Start-Sleep -Seconds 60
}
$menyala = Stop-Filee
Set-Aktif $Nama
if ($menyala) {
  $p = Start-Process -FilePath (Join-Path $Aktif 'Filee.exe') -ArgumentList '--background', '--whats-new' -PassThru
  Start-Sleep -Seconds 10
  if ($p.HasExited -and -not (Get-ProsesFilee)) {
    if ($lama) { Set-Aktif $lama; Start-Process -FilePath (Join-Path $Aktif 'Filee.exe') -ArgumentList '--background' }
    throw "Versi $Nama tertutup sendiri, dikembalikan ke $lama"
  }
}
$s = Read-Status
$s.aktif = $Nama; if ($lama) { $s.sebelumnya = $lama }
Save-Status $s
Write-Log "Dipakai: $Nama (sebelumnya $lama)"
# Hanya versi yang dipakai dan satu versi sebelumnya yang disimpan.
Get-ChildItem -LiteralPath $FolderVersi -Directory | Where-Object { $_.Name -match '^\d+\.\d+\.\d+(-\d+)?$' -and $_.Name -notin $Nama, $s.sebelumnya } | ForEach-Object {
  try { Remove-Item -LiteralPath $_.FullName -Recurse -Force; Write-Log "Versi $($_.Name) dihapus" } catch { Write-Log "Versi $($_.Name) belum bisa dihapus" }
}
