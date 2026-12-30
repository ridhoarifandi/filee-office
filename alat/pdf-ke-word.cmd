@echo off
rem Cadangan PDF ke Word: Microsoft Word sendiri yang membaca PDF-nya. Hasilnya di sebelah file asli.
title PDF ke Word
if "%~1"=="" echo Klik kanan file PDF, pilih Kirim ke, lalu "PDF ke Word (pakai Word)".& echo Tekan tombol apa saja untuk menutup.& pause > nul & exit /b 1
set FILEE_OFFICE_PDF=1
set "CATATAN=%TEMP%\filee-pdf-ke-word-%RANDOM%.txt"
echo Word sedang membaca PDF, tunggu sebentar...
"%~dp0..\versi\aktif\filee-cli.exe" convert %* --to docx > "%CATATAN%" 2>&1
if errorlevel 1 goto gagal
del "%CATATAN%"
echo Selesai. File Word-nya ada di sebelah PDF.
exit /b 0
:gagal
echo.
echo Ada file yang tidak bisa diubah. Rinciannya:
type "%CATATAN%"
del "%CATATAN%"
echo.
echo Tekan tombol apa saja untuk menutup jendela ini.
pause > nul
exit /b 1
