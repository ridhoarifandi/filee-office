# Memasang Filee versi kita ke Windows untuk pengguna ini: jadwal update, menu Start, dan menu "Kirim ke".
#   pasang.ps1 -Bahasa en   memakai bahasa lain di jendela Filee. Bawaannya Indonesia
#   pasang.ps1 -Lepas   mencabut semuanya. Folder project tidak disentuh.
param([switch]$Lepas, [string]$Bahasa = 'id')
. (Join-Path $PSScriptRoot 'bersama.ps1')
$tugas = 'Filee - update otomatis'
$mulai = Join-Path ([Environment]::GetFolderPath('Programs')) 'Filee.lnk'
$kirim = Join-Path ([Environment]::GetFolderPath('SendTo')) 'PDF ke Word (pakai Word).lnk'
if ($Lepas) {
  Unregister-ScheduledTask -TaskName $tugas -Confirm:$false -ErrorAction SilentlyContinue
  $mulai, $kirim | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { Remove-Item -LiteralPath $_ }
  Write-Host 'Jadwal, menu Start, dan menu Kirim ke sudah dicabut.'; return
}
if (-not (Get-NamaAktif)) { throw 'Belum ada versi yang dipakai' }
$aksi = New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\conhost.exe" -WorkingDirectory $Akar `
  -Argument "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$PSScriptRoot\update.ps1`""
$waktu = New-ScheduledTaskTrigger -Daily -At 12:30
$setelan = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -RunOnlyIfNetworkAvailable `
  -ExecutionTimeLimit (New-TimeSpan -Hours 4) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $tugas -Action $aksi -Trigger $waktu -Settings $setelan -Force `
  -Description 'Seminggu sekali mengecek rilis baru Filee, mengujinya, lalu memakainya kalau lolos.' | Out-Null
$sh = New-Object -ComObject WScript.Shell
$p = $sh.CreateShortcut($mulai); $p.TargetPath = Join-Path $Aktif 'Filee.exe'; $p.WorkingDirectory = $Aktif; $p.Description = 'Convert file dengan Ctrl + seret'; $p.Save()
$p = $sh.CreateShortcut($kirim); $p.TargetPath = Join-Path $PSScriptRoot 'pdf-ke-word.cmd'; $p.IconLocation = (Join-Path $Aktif 'Filee.exe') + ',0'; $p.Save()
Write-Host 'Terpasang: jadwal update harian, menu Start "Filee", dan menu Kirim ke "PDF ke Word (pakai Word)".' -ForegroundColor Green
# Setelan Filee baru ada sesudah dibuka pertama kali.
$exe = Join-Path $Aktif 'Filee.exe'
if (-not (Test-Path -LiteralPath (Join-Path $env:APPDATA 'Filee\settings.json'))) { Start-Process -FilePath $exe -ArgumentList '--background'; Start-Sleep -Seconds 12 }
[void](Stop-Filee)
Disable-UpdateBawaan
Start-Process -FilePath $exe -ArgumentList "--language=$Bahasa", '--background'
Write-Host 'Filee menyala di pojok kanan bawah layar.' -ForegroundColor Green
