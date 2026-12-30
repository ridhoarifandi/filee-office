# Dipakai semua skrip di folder ini. Ditulis untuk Windows PowerShell 5.1, yang selalu ada di Windows.
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072
$Akar = Split-Path -Parent $PSScriptRoot
$Kode = Join-Path $Akar 'kode'
$Tambahan = Join-Path $Akar 'tambahan'
$FolderVersi = Join-Path $Akar 'versi'
$Aktif = Join-Path $FolderVersi 'aktif'
$FolderLog = Join-Path $Akar 'log'
$BerkasStatus = Join-Path $FolderVersi 'status.json'
$Pwsh = Join-Path $Akar '.alat\pwsh\pwsh.exe'
$Repo = 'KnifeLemon/Filee'
$Utf8 = New-Object Text.UTF8Encoding($false)
[void][IO.Directory]::CreateDirectory($FolderLog)
[void][IO.Directory]::CreateDirectory($FolderVersi)

function Write-Log([string]$Teks) {
  $baris = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $Teks"
  Write-Host $baris
  [IO.File]::AppendAllText((Join-Path $FolderLog 'update.txt'), "$baris`r`n", $Utf8)
}

# Status: versi aktif, versi sebelumnya, kapan terakhir dicek, dan versi yang ditolak pengguna atau gagal uji.
function Read-Status {
  $s = [ordered]@{ aktif = ''; sebelumnya = ''; terakhirCek = ''; dilewati = @(); gagal = '' ; gagalKali = 0 }
  if (Test-Path -LiteralPath $BerkasStatus) {
    $d = [IO.File]::ReadAllText($BerkasStatus) | ConvertFrom-Json
    foreach ($k in @($s.Keys)) { if ($null -ne $d.$k) { $s[$k] = $d.$k } }
  }
  $s.dilewati = @($s.dilewati)
  $s
}
function Save-Status($S) {
  $sementara = "$BerkasStatus.baru"
  [IO.File]::WriteAllText($sementara, ($S | ConvertTo-Json -Depth 4), $Utf8)
  Move-Item -LiteralPath $sementara -Destination $BerkasStatus -Force
}

# Menjalankan program sambil menyimpan keluarannya. Mengembalikan kode keluarnya.
function Invoke-Program([string]$Nama, [string]$Program, [string[]]$Argumen, [string]$Di = $Kode, [int]$BatasMenit = 30, [hashtable]$Lingkungan = @{}) {
  $catatan = Join-Path $FolderLog "$Nama.txt"
  $i = New-Object Diagnostics.ProcessStartInfo
  $i.FileName = $env:ComSpec
  $isi = (@($Program) + $Argumen | ForEach-Object { if ($_ -match '[\s&|<>^()=;,!]') { '"' + $_ + '"' } else { $_ } }) -join ' '
  $i.Arguments = "/d /s /c `"$isi > `"$catatan`" 2>&1`""
  $i.WorkingDirectory = $Di
  $i.UseShellExecute = $false
  $i.CreateNoWindow = $true
  foreach ($k in $Lingkungan.Keys) { $i.EnvironmentVariables[$k] = "$($Lingkungan[$k])" }
  $p = [Diagnostics.Process]::Start($i)
  try { $p.PriorityClass = 'BelowNormal' } catch {}
  if (-not $p.WaitForExit($BatasMenit * 60000)) {
    & taskkill.exe /PID $p.Id /T /F | Out-Null
    [IO.File]::AppendAllText($catatan, "`r`nDihentikan: lewat $BatasMenit menit.`r`n", $Utf8)
    return 999
  }
  $p.ExitCode
}
function Assert-Program([string]$Nama, [string]$Program, [string[]]$Argumen, [string]$Di = $Kode, [int]$BatasMenit = 30) {
  $k = Invoke-Program $Nama $Program $Argumen $Di $BatasMenit
  if ($k) { throw "$Nama gagal (kode $k). Lihat log\$Nama.txt" }
}

# Notifikasi Windows, atas nama "Filee".
function Send-Notifikasi([string]$Judul, [string]$Isi, [string]$Alamat = '', [string]$TeksAlamat = 'Lihat yang baru') {
  try {
    $id = 'Filee.VersiKita'
    $kunci = "HKCU:\Software\Classes\AppUserModelId\$id"
    if (-not (Test-Path $kunci)) { New-Item $kunci -Force | Out-Null }
    Set-ItemProperty $kunci DisplayName 'Filee'
    $ikon = Join-Path $Aktif 'filee.png'
    if (Test-Path -LiteralPath $ikon) { Set-ItemProperty $kunci IconUri $ikon }
    [void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
    [void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime]
    $aman = { param($t) [Security.SecurityElement]::Escape($t) }
    $tombol = ''
    if ($Alamat) { $tombol += "<action content=`"$(& $aman $TeksAlamat)`" activationType=`"protocol`" arguments=`"$(& $aman $Alamat)`"/>" }
    $tombol += "<action content=`"Buka folder`" activationType=`"protocol`" arguments=`"$(& $aman ([Uri]$Akar).AbsoluteUri)`"/>"
    $x = New-Object Windows.Data.Xml.Dom.XmlDocument
    $x.LoadXml("<toast duration=`"long`"><visual><binding template=`"ToastGeneric`"><text>$(& $aman $Judul)</text><text>$(& $aman $Isi)</text></binding></visual><actions>$tombol</actions></toast>")
    $t = New-Object Windows.UI.Notifications.ToastNotification $x
    [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($id).Show($t)
    Write-Log "Notifikasi: $Judul. $Isi"
  } catch { Write-Log "Notifikasi gagal tampil: $($_.Exception.Message)" }
}

# Proses Filee yang berjalan dari folder versi milik project ini saja.
function Get-ProsesFilee {
  @(Get-Process Filee -ErrorAction SilentlyContinue | Where-Object { try { $_.Path -like "$FolderVersi\*" } catch { $false } })
}
function Get-Prosesor($P) { $t = 0.0; foreach ($x in $P) { try { $t += $x.TotalProcessorTime.TotalSeconds } catch {} }; $t }
# Sibuk: ada program convert di bawahnya, atau prosesornya masih dipakai.
function Test-Sibuk {
  $p = Get-ProsesFilee
  if (-not $p) { return $false }
  $anak = @(Get-CimInstance Win32_Process -Property ParentProcessId, Name | Where-Object { $p.Id -contains $_.ParentProcessId -and $_.Name -ne 'conhost.exe' })
  if ($anak) { return $true }
  $awal = Get-Prosesor $p
  Start-Sleep -Seconds 5
  $p | ForEach-Object { $_.Refresh() }
  ((Get-Prosesor $p) - $awal) -gt 0.5
}
function Stop-Filee {
  $p = Get-ProsesFilee
  if (-not $p) { return $false }
  Start-Process -FilePath $p[0].Path -ArgumentList '--quit' -WindowStyle Hidden
  $batas = (Get-Date).AddSeconds(25)
  while ((Get-ProsesFilee) -and (Get-Date) -lt $batas) { Start-Sleep -Milliseconds 400 }
  if (Get-ProsesFilee) { throw 'Filee tidak mau tertutup' }
  $true
}

# "versi\aktif" adalah penunjuk (junction) ke folder versi yang dipakai. Menggantinya tidak menyentuh isi versi mana pun.
function Test-Penunjuk { try { [bool]([IO.File]::GetAttributes($Aktif) -band [IO.FileAttributes]::ReparsePoint) } catch { $false } }
# Kosong kalau belum ada, atau kalau penunjuknya mengarah ke tempat lama karena folder project dipindah.
function Get-NamaAktif {
  if (-not (Test-Penunjuk)) { return '' }
  $ke = "$(@((Get-Item -LiteralPath $Aktif -Force).Target)[0])"
  if ((Split-Path -Parent $ke) -ne $FolderVersi -or -not (Test-Path -LiteralPath $ke)) { return '' }
  Split-Path -Leaf $ke
}
function Set-Aktif([string]$Nama) {
  $tujuan = Join-Path $FolderVersi $Nama
  if (-not (Test-Path -LiteralPath (Join-Path $tujuan 'Filee.exe'))) { throw "Versi $Nama tidak lengkap" }
  $lama = Get-NamaAktif
  if (Test-Penunjuk) { [IO.Directory]::Delete($Aktif) }   # menghapus penunjuknya saja
  elseif (Test-Path -LiteralPath $Aktif) { throw "$Aktif bukan penunjuk, tidak diganti" }
  try { New-Item -ItemType Junction -Path $Aktif -Target $tujuan | Out-Null }
  catch { if ($lama) { New-Item -ItemType Junction -Path $Aktif -Target (Join-Path $FolderVersi $lama) | Out-Null }; throw }
}

# Benar kalau daftar berkas sebuah rilis ditandatangani pembuat Filee. Kuncinya hanya ada di PC pembuatnya, jadi akun
# GitHub yang dibobol saja tidak cukup untuk membuat rilis palsu. Kunci umumnya disimpan di kunci-rilis.txt (ECDSA P-256).
function Test-TandaTangan([byte[]]$Data, [string]$TandaTangan) {
  try {
    $spki = [Convert]::FromBase64String([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'kunci-rilis.txt')).Trim())
    $tanda = [Convert]::FromBase64String($TandaTangan.Trim())
    if ($spki.Length -ne 91 -or $tanda.Length -ne 64) { return $false }
    [byte[]]$blob = [BitConverter]::GetBytes([int]0x31534345) + [BitConverter]::GetBytes([int]32) + $spki[27..90]
    $kunci = [Security.Cryptography.CngKey]::Import($blob, [Security.Cryptography.CngKeyBlobFormat]::EccPublicBlob)
    $e = New-Object Security.Cryptography.ECDsaCng $kunci
    $e.HashAlgorithm = [Security.Cryptography.CngAlgorithm]::Sha256
    $e.VerifyData($Data, $tanda)
  } catch { $false }
}
function Get-Isi([string]$Alamat) {
  $w = New-Object Net.WebClient
  $w.Headers['User-Agent'] = 'filee-versi-sendiri'
  try { , $w.DownloadData($Alamat) } finally { $w.Dispose() }
}

# Pemberitahuan rilis bawaan Filee dimatikan: di versi kita, alat\update.ps1 yang mengurusnya. Hanya saat Filee tertutup.
function Disable-UpdateBawaan {
  $f = Join-Path $env:APPDATA 'Filee\settings.json'
  if (-not (Test-Path -LiteralPath $f) -or (Get-ProsesFilee)) { return }
  $isi = [IO.File]::ReadAllText($f)
  $baru = $isi -replace '("checkForUpdates"\s*:\s*)true', '${1}false'
  if ($baru -ne $isi) { [IO.File]::WriteAllText($f, $baru, $Utf8); Write-Log 'Pemberitahuan update bawaan Filee dimatikan' }
}
