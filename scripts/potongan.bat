@echo off
rem F2: laba dari potongan marketplace asli (export EasyBoss template "Keuangan").
cd /d "%~dp0.."
set /p EXPORT=Tempel path file export EasyBoss (.xlsx):
set /p HPP=Tempel path spreadsheet keuangan berisi master HPP (.xlsx):
set EXPORT=%EXPORT:"=%
set HPP=%HPP:"=%
for %%F in ("%EXPORT%") do set "NAME=%%~nF"
".venv\Scripts\python.exe" -m keuangan.settlement "%EXPORT%" "%HPP%" "HASIL\Potongan %NAME%"
if exist "HASIL\Potongan %NAME%\laporan_potongan.md" start "" notepad "HASIL\Potongan %NAME%\laporan_potongan.md"
pause
