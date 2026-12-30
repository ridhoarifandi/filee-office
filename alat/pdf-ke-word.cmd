@echo off
rem Cadangan PDF ke Word: Microsoft Word sendiri yang membaca PDF-nya. Hasilnya di sebelah file asli.
title PDF ke Word
if "%~1"=="" echo Klik kanan file PDF, pilih Kirim ke, lalu "PDF ke Word (pakai Word)".& pause & exit /b 1
set FILEE_OFFICE_PDF=1
echo Word sedang membaca PDF, tunggu sebentar...
"%~dp0..\versi\aktif\filee-cli.exe" convert %* --to docx
if errorlevel 1 pause
