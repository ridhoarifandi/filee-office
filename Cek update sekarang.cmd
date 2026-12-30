@echo off
title Filee - cek update
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0alat\update.ps1" -Sekarang
echo Tekan tombol apa saja untuk menutup jendela ini.
pause > nul
