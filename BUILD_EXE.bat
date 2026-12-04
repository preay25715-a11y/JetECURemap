@echo off
cd /d "%~dp0"
echo === Building Jet ECU Remap (32-bit, works for K-line and CANBUS) ===
where dotnet >nul 2>nul
if errorlevel 1 goto nodotnet
dotnet publish -c Release -r win-x86 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o "%~dp0..\JetECURemap"
if errorlevel 1 goto failed
echo.
echo DONE. Open folder JetECURemap  next to this project folder, then double-click JetECURemap.exe
goto end
:nodotnet
echo dotnet was not found. Install .NET 8 SDK first: https://dotnet.microsoft.com/download/dotnet/8.0
goto end
:failed
echo Build FAILED. Read the error above.
:end
echo.
pause
