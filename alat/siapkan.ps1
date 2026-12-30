# Menyiapkan folder ini sesudah diunduh dari GitHub: mengambil kode resmi Filee dan PowerShell 7 (hanya untuk project ini).
# Aman dijalankan berulang. Butuh .NET SDK 10 dan Git.
. (Join-Path $PSScriptRoot 'bersama.ps1')
foreach ($p in 'git', 'dotnet') { if (-not (Get-Command $p -ErrorAction SilentlyContinue)) { throw "$p belum terpasang" } }
if (-not (@(& dotnet --list-sdks) -match '^10\.')) { throw '.NET SDK 10 belum terpasang: https://dotnet.microsoft.com/download' }
if (-not (Test-Path -LiteralPath (Join-Path $Kode '.git'))) {
  Write-Log 'Mengambil kode resmi Filee'
  Assert-Program 'git-klona' 'git' @('clone', '--origin', 'resmi', "https://github.com/$Repo.git", $Kode) $Akar
}
if (-not (Test-Path -LiteralPath $Pwsh)) {
  Write-Log 'Mengambil PowerShell 7'
  Assert-Program 'pwsh' 'dotnet' @('tool', 'install', 'PowerShell', '--version', '7.6.11', '--tool-path', (Split-Path $Pwsh)) $Akar
}
Write-Log 'Siap dirakit: alat\rakit.ps1 -Tag v2.8.0'
