@echo off
rem Rekap keuangan bulanan dari spreadsheet. Seret file .xlsx ke ikon ini, atau jalankan lalu tempel path file.
cd /d "%~dp0.."
set "FILE=%~1"
if "%FILE%"=="" set /p FILE=Tempel path file spreadsheet keuangan (.xlsx):
set FILE=%FILE:"=%
for %%F in ("%FILE%") do set "NAME=%%~nF"
".venv\Scripts\python.exe" -m keuangan.recap "%FILE%" "HASIL\%NAME%"
if exist "HASIL\%NAME%\laporan.md" start "" notepad "HASIL\%NAME%\laporan.md"
pause
