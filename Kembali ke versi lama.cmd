@echo off
title Filee - kembali ke versi lama
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0alat\kembali.ps1"
echo Tekan tombol apa saja untuk menutup jendela ini.
pause > nul
