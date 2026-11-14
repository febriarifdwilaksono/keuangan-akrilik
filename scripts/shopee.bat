@echo off
rem Laba Shopee dari export "Pesanan Saya" (zip/xlsx) + HPP dari spreadsheet keuangan.
cd /d "%~dp0.."
set /p ORDERS=Tempel path export Pesanan Saya Shopee (.zip / .xlsx):
set /p HPP=Tempel path spreadsheet keuangan berisi master HPP (.xlsx):
set ORDERS=%ORDERS:"=%
set HPP=%HPP:"=%
for %%F in ("%ORDERS%") do set "NAME=%%~nF"
".venv\Scripts\python.exe" -m keuangan.shopee "%ORDERS%" "%HPP%" --out "HASIL\Shopee %NAME%"
if exist "HASIL\Shopee %NAME%\laporan_shopee.md" start "" notepad "HASIL\Shopee %NAME%\laporan_shopee.md"
pause
