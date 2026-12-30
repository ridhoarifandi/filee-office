@echo off
rem Membuka Filee. Filee tetap hidup di pojok kanan bawah layar (dekat jam) walau jendelanya ditutup.
rem Untuk mematikannya: klik kanan ikon Filee di sana, pilih Quit.
if not exist "%~dp0versi\aktif\Filee.exe" (
  echo Filee belum dirakit. Jalankan alat\rakit.ps1, lalu alat\ganti.ps1 dan alat\pasang.ps1.
  echo Tekan tombol apa saja untuk menutup jendela ini.
  pause > nul
  exit /b 1
)
start "" "%~dp0versi\aktif\Filee.exe"
