@echo off
cd /d "%~dp0"
echo === Build installer: Jet ECU Remap ===
where dotnet >nul 2>nul
if errorlevel 1 goto nodotnet
set VER=1.0.0
for /f "tokens=2 delims=<>" %%v in ('findstr "<Version>" HondaKLineFlasher.vbproj') do set VER=%%v
echo Version: %VER%
if exist publish_out rmdir /s /q publish_out
dotnet publish -c Release -r win-x86 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o "%~dp0publish_out"
if errorlevel 1 goto failed
set ISCC=
for %%V in (5 6 7) do (
  if exist "%ProgramFiles(x86)%\Inno Setup %%V\ISCC.exe" set ISCC=%ProgramFiles(x86)%\Inno Setup %%V\ISCC.exe
  if exist "%ProgramFiles%\Inno Setup %%V\ISCC.exe" set ISCC=%ProgramFiles%\Inno Setup %%V\ISCC.exe
  if exist "%LocalAppData%\Programs\Inno Setup %%V\ISCC.exe" set ISCC=%LocalAppData%\Programs\Inno Setup %%V\ISCC.exe
)
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe
if exist "%LocalAppData%\Programs\Inno Setup 6\ISCC.exe" set ISCC=%LocalAppData%\Programs\Inno Setup 6\ISCC.exe
if "%ISCC%"=="" goto noinno
"%ISCC%" /DMyVersion=%VER% installer.iss
if errorlevel 1 goto failed
echo.
echo DONE. Installer (v%VER%) is at: installer\JetECURemap_Setup.exe
goto end
:noinno
echo Inno Setup 6 not found. Install it free from https://jrsoftware.org/isdl.php then run this file again.
goto end
:nodotnet
echo dotnet was not found. Install .NET 8 SDK first: https://dotnet.microsoft.com/download/dotnet/8.0
goto end
:failed
echo FAILED. Read the error above.
:end
echo.
pause
