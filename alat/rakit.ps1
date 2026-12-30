# Merakit satu rilis Filee resmi ditambah isi folder "tambahan", lalu mengujinya. Hasilnya versi\<nama>, belum dipakai.
#   rakit.ps1 -Tag v2.8.0            rakit dan uji
#   rakit.ps1 -Tag v2.8.0 -HanyaContoh   rakit, lalu hanya convert contoh (uji resmi dilewati)
#   rakit.ps1 -Tag v2.8.0 -Siapkan   hanya menyiapkan folder kode, untuk mengembangkan
param([Parameter(Mandatory)][string]$Tag, [switch]$Siapkan, [switch]$HanyaContoh)
. (Join-Path $PSScriptRoot 'bersama.ps1')
if ($Tag -notmatch '^v\d+\.\d+\.\d+$') { throw "Nama rilis tidak dikenal: $Tag" }
$nomor = $Tag.Substring(1)

function Install-Tambahan {
  # Berkas tambahan kita selalu berkas baru, jadi tidak pernah bentrok dengan kode resmi.
  Get-ChildItem -LiteralPath $Tambahan -Recurse -File | ForEach-Object {
    $ke = Join-Path $Kode $_.FullName.Substring($Tambahan.Length + 1)
    if (& git -C $Kode ls-files -- $ke) { throw "Filee resmi sekarang punya berkas bernama sama: $ke" }
    [void][IO.Directory]::CreateDirectory((Split-Path $ke))
    Copy-Item -LiteralPath $_.FullName -Destination $ke -Force
  }
  # Hanya dua baris kode resmi yang disentuh. Yang pertama wajib: mendaftarkan mesin Office.
  $daftar = Join-Path $Kode 'src\Filee.Engines\EngineRegistry.cs'
  $isi = [IO.File]::ReadAllText($daftar)
  $pola = [regex]'(?m)^(?<awal>[ \t]*)new LibreOfficeConverter\(.*\),[ \t]*\r?\n'
  if ($pola.Matches($isi).Count -ne 1) { throw 'Daftar mesin di Filee resmi berubah bentuk' }
  $isi = $pola.Replace($isi, { param($m) $m.Value + $m.Groups['awal'].Value + "new MicrosoftOfficeConverter(env, loggers?.CreateLogger<MicrosoftOfficeConverter>()), // versi kita`r`n" })
  [IO.File]::WriteAllText($daftar, $isi, $Utf8)
  # Yang kedua boleh gagal: kompres PDF ikut mencoba Ghostscript. Tanpa itu kompres tetap jalan dengan cara bawaan.
  $pdf = Join-Path $Kode 'src\Filee.Engines\Pdf\PdfSharpConverter.cs'
  $lama = 'options.CompressWithGhostscript ? GhostscriptConverter.Locate() : null'
  $isi = [IO.File]::ReadAllText($pdf)
  if (([regex]::Matches($isi, [regex]::Escape($lama))).Count -eq 1) {
    [IO.File]::WriteAllText($pdf, $isi.Replace($lama, 'PdfFormCheck.MayUseGhostscript(options, step.InputPath) ? GhostscriptConverter.Locate() : null'), $Utf8)
  } else { Write-Log 'Catatan: Ghostscript otomatis tidak terpasang, kode kompres resmi sudah berubah' }
}

Write-Log "Menyiapkan kode $Tag"
Assert-Program 'git-ambil' 'git' @('checkout', '--force', '--detach', $Tag)
Assert-Program 'git-bersih' 'git' @('clean', '-fdq', 'src', 'tests')
Install-Tambahan
if ($Siapkan) { Write-Log 'Folder kode siap'; return }

Write-Log 'Mengunduh huruf dan mesin kecil'
Assert-Program 'huruf' $Pwsh @('-NoProfile', '-File', 'build\fetch-fonts.ps1')
Assert-Program 'mesin' $Pwsh @('-NoProfile', '-File', 'build\fetch-engines.ps1', '-Only', 'rhwp,pandoc,7zip')

$hasil = Join-Path $FolderVersi '.rakitan'
if (Test-Path -LiteralPath $hasil) { Remove-Item -LiteralPath $hasil -Recurse -Force }
Write-Log 'Merakit'
foreach ($p in 'Filee.App', 'Filee.Cli') {
  Assert-Program "rakit-$p" 'dotnet' @('publish', "src\$p\$p.csproj", '-c', 'Release', '-r', 'win-x64', '--self-contained', "-p:Version=$nomor",
    '-p:PublishReadyToRun=true', '-p:FileeRelease=true', '-m:8', '-nologo', '-v:q', '-o', $hasil)
}
Get-ChildItem -LiteralPath $hasil -Filter 'lib*.pdb' | Remove-Item
[void][IO.Directory]::CreateDirectory("$hasil\cli")
[IO.File]::WriteAllText("$hasil\cli\filee.cmd", "@`"%~dp0..\filee-cli.exe`" %*`r`n", [Text.Encoding]::ASCII)
Assert-Program 'mesin-ikut' $Pwsh @('-NoProfile', '-Command', "& '.\build\fetch-engines.ps1' -Only rhwp,7zip,ghostscript -Destination '$hasil\engines' -RuntimeTo '$hasil'")
foreach ($b in 'Filee.exe', 'filee-cli.exe', 'vcruntime140.dll', 'engines\rhwp\rhwp.exe', 'engines\7zip\7z.exe') {
  if (-not (Test-Path -LiteralPath (Join-Path $hasil $b))) { throw "Hasil rakitan tidak lengkap: $b" }
}
$ikon = Get-ChildItem (Join-Path $Kode 'src\Filee.App\Assets') -Recurse -Filter 'filee*.png' | Sort-Object Length -Descending | Select-Object -First 1
if ($ikon) { Copy-Item -LiteralPath $ikon.FullName "$hasil\filee.png" }

& (Join-Path $PSScriptRoot 'uji.ps1') -Hasil $hasil -HanyaContoh:$HanyaContoh

if (-not $HanyaContoh) { [IO.File]::WriteAllText("$hasil\lolos-uji.txt", "$Tag lolos semua uji $(Get-Date -Format 'yyyy-MM-dd HH:mm')", $Utf8) }
$nama = $nomor; $n = 1
while (Test-Path -LiteralPath (Join-Path $FolderVersi $nama)) { $n++; $nama = "$nomor-$n" }
Move-Item -LiteralPath $hasil -Destination (Join-Path $FolderVersi $nama)
Write-Log "Versi $nama siap"
$nama
