@echo off
rem Rekap bulanan semua toko -> file spreadsheet di Google Drive (folder Data Keuangan).
rem Folder bulan berisi bulan.json + file export pesanan, contoh: DATA\2026-08
cd /d "%~dp0.."
set /p BULAN=Bulan (YYYY-MM), contoh 2026-08:
".venv\Scripts\python.exe" -m keuangan.monthly "DATA\%BULAN%"
pause
