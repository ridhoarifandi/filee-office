# Update otomatis Filee versi kita. Dijalankan Task Scheduler tiap hari, tapi hanya mengecek rilis baru seminggu sekali.
#   update.ps1             seperti dijalankan Windows
#   update.ps1 -Sekarang   cek sekarang juga
#   update.ps1 -UjiNotif   hanya menampilkan contoh notifikasi
param([switch]$Sekarang, [switch]$UjiNotif, [string]$Tag = '')
. (Join-Path $PSScriptRoot 'bersama.ps1')
if ($UjiNotif) { Send-Notifikasi 'Notifikasi Filee aktif' 'Windows akan memberi tahu di sini setiap kali Filee diperbarui.'; return }

$giliran = New-Object Threading.Mutex $false, 'Local\FileeVersiKitaUpdate'
try { $dapat = $giliran.WaitOne(0) } catch [Threading.AbandonedMutexException] { $dapat = $true }
if (-not $dapat) { Write-Log 'Update lain sedang berjalan'; return }
$rilis = $null
try {
  $s = Read-Status
  $s.aktif = Get-NamaAktif
  if (-not $s.aktif) { throw 'Belum ada versi yang dipakai. Jalankan alat\pasang.ps1 dulu' }
  if (-not ($Sekarang -or $Tag) -and $s.terakhirCek -and ((Get-Date) - [datetime]$s.terakhirCek).TotalDays -lt 6.5) { return }
  # Merakit memakai prosesor beberapa menit: tidak saat laptop memakai baterai. Besok dicoba lagi.
  $baterai = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue | Select-Object -First 1
  if (-not ($Sekarang -or $Tag) -and $baterai -and $baterai.BatteryStatus -eq 1) { Write-Log 'Memakai baterai, ditunda'; return }

  $kepala = @{ 'User-Agent' = 'filee-versi-sendiri'; Accept = 'application/vnd.github+json' }
  try {
    $rilis = if ($Tag) { Invoke-RestMethod "https://api.github.com/repos/$Repo/releases/tags/$Tag" -Headers $kepala -TimeoutSec 30 }
             else { Invoke-RestMethod "https://api.github.com/repos/$Repo/releases/latest" -Headers $kepala -TimeoutSec 30 }
    $commit = Invoke-RestMethod "https://api.github.com/repos/$Repo/commits/$($rilis.tag_name)" -Headers $kepala -TimeoutSec 30
  } catch { Write-Log "GitHub belum bisa dihubungi, dicoba lagi besok: $($_.Exception.Message)"; $rilis = $null; return }

  $baru = $rilis.tag_name
  if ($baru -notmatch '^v\d+\.\d+\.\d+$') { throw "Nama rilis tidak dikenal: $baru" }
  $sekarangVersi = [version](($s.aktif -split '-')[0])
  if (-not $Tag -and [version]$baru.Substring(1) -le $sekarangVersi) {
    Write-Log "Sudah terbaru ($($s.aktif))"
    $s.terakhirCek = (Get-Date).ToString('s'); Save-Status $s
    return
  }
  if (-not $Tag -and ($s.dilewati -contains $baru -or ($s.gagal -eq $baru -and $s.gagalKali -ge 3))) {
    Write-Log "$baru dilewati"
    $s.terakhirCek = (Get-Date).ToString('s'); Save-Status $s
    return
  }

  Write-Log "Rilis baru: $baru (sekarang $($s.aktif))"
  $daftar = $rilis.assets | Where-Object { $_.name -eq "Filee-$($baru.Substring(1))-SHA256SUMS.txt" }
  $tanda = $rilis.assets | Where-Object { $_.name -eq "Filee-$($baru.Substring(1))-SHA256SUMS.txt.sig" }
  # Tanda tangannya dibuat dengan tangan, jadi bisa menyusul sesudah rilisnya muncul. Besok dicoba lagi.
  if (-not $daftar -or -not $tanda) { Write-Log "Rilis $baru belum ditandatangani pembuatnya, ditunggu"; $rilis = $null; return }
  $isi = Get-Isi $daftar.browser_download_url
  if (-not (Test-TandaTangan $isi ([Text.Encoding]::ASCII.GetString((Get-Isi $tanda.browser_download_url)))) -or
      [Text.Encoding]::ASCII.GetString($isi) -notmatch "Filee-$([regex]::Escape($baru.Substring(1)))-win-Setup\.exe") { throw "Tanda tangan rilis $baru tidak sah" }
  $sisa = (New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($Akar))).AvailableFreeSpace / 1GB
  if ($sisa -lt 8) { throw "Ruang disk tinggal $([int]$sisa) GB, butuh 8 GB" }
  Assert-Program 'git-rilis' 'git' @('fetch', '--force', 'resmi', "refs/tags/${baru}:refs/tags/$baru")
  $sha = (& git -C $Kode rev-parse "$baru^{commit}").Trim()
  if ($sha -ne $commit.sha) { throw "Kode $baru yang diunduh berbeda dengan yang tercatat di GitHub" }

  # Sudah dirakit dan lolos uji tapi belum sempat dipakai, misalnya karena Filee sibuk terus: tidak dirakit ulang.
  $ubah = (Get-ChildItem -LiteralPath $Tambahan -Recurse -File | Sort-Object LastWriteTime -Descending | Select-Object -First 1).LastWriteTime
  $nama = Get-ChildItem -LiteralPath $FolderVersi -Directory | Where-Object { ($_.Name -split '-')[0] -eq $baru.Substring(1) -and $_.Name -ne $s.aktif } |
    Where-Object { $l = Join-Path $_.FullName 'lolos-uji.txt'; (Test-Path -LiteralPath $l) -and (Get-Item -LiteralPath $l).LastWriteTime -gt $ubah } | Select-Object -Last 1 -ExpandProperty Name
  if ($nama) { Write-Log "Memakai rakitan $nama yang sudah lolos uji" }
  else { $nama = @(& (Join-Path $PSScriptRoot 'rakit.ps1') -Tag $baru)[-1] }
  & (Join-Path $PSScriptRoot 'ganti.ps1') -Nama $nama

  $s = Read-Status
  $s.terakhirCek = (Get-Date).ToString('s'); $s.gagal = ''; $s.gagalKali = 0
  Save-Status $s
  Send-Notifikasi "Filee diperbarui ke $($baru.Substring(1))" 'Sudah diuji dan langsung dipakai. Versi lama disimpan. Kalau ada masalah, klik dua kali "Kembali ke versi lama" di foldernya.' $rilis.html_url
}
catch {
  $sebab = $_.Exception.Message
  Write-Log "GAGAL: $sebab"
  $s = Read-Status
  $s.terakhirCek = (Get-Date).ToString('s')
  if ($rilis) {
    if ($s.gagal -eq $rilis.tag_name) { $s.gagalKali++ } else { $s.gagal = $rilis.tag_name; $s.gagalKali = 1 }
    Save-Status $s
    Send-Notifikasi "Filee $($rilis.tag_name.TrimStart('v')) belum dipakai" "Tidak lolos pemeriksaan, jadi versi $(Get-NamaAktif) tetap jalan seperti biasa. $sebab" $rilis.html_url 'Lihat rilisnya'
  }
  else { Save-Status $s; Send-Notifikasi 'Update Filee terhenti' $sebab }
  exit 1
}
finally { $giliran.ReleaseMutex(); $giliran.Dispose() }
