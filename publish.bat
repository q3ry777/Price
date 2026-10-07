@echo off
cd /d "%~dp0"
dotnet publish -c Release -r win-x64 --self-contained false -o out
echo Готово: out\PriceTagOcr.exe
pause
