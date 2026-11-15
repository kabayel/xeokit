@echo off
rem Builds the K-Tech_addons Excel add-in (XLL) and its tests, runs the tests, and collects the output in addin-xll\dist\.
rem Signing (optional): set KTECH_SIGN_PFX (a .pfx file; KTECH_SIGN_PFX_PASSWORD if it has one) or KTECH_SIGN_SHA1 (the thumbprint of a
rem certificate in the user's store) and both XLLs are signed with SHA-256 and a timestamp (KTECH_SIGN_TIMESTAMP, default DigiCert).
rem Without either variable the XLLs stay unsigned and a notice is printed.
rem Callable from any directory.  Needs only VS Build Tools (MSBuild) and access to nuget.org.
setlocal
set "HERE=%~dp0"
set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
set "NUGET_ROOT=%NUGET_PACKAGES%"
if "%NUGET_ROOT%"=="" set "NUGET_ROOT=%USERPROFILE%\.nuget\packages"
set "OUT=%HERE%bin\Release"
set "DIST=%HERE%dist"
rem The version is the first three parts of AssemblyVersion (Properties\AssemblyInfo.cs): one place for the ribbon, the viewer and version.txt.
set "VERSION="
for /f tokens^=2^ delims^=^" %%V in ('findstr /b /c:"[assembly: AssemblyVersion(" "%HERE%Properties\AssemblyInfo.cs"') do for /f "tokens=1-3 delims=." %%a in ("%%V") do set "VERSION=%%a.%%b.%%c"
if not defined VERSION (
  echo AssemblyInfo.cs icinde AssemblyVersion bulunamadi.
  exit /b 1
)

if not exist "%MSBUILD%" (
  echo MSBuild bulunamadi: "%MSBUILD%"
  exit /b 1
)

rem WebView2Loader.dll comes from the NuGet package the project references: its version is read from K-Tech_addons.csproj
rem (the 4th "-separated field of the PackageReference line), so the two never drift apart.
set "WV2_VERSION="
for /f tokens^=4^ delims^=^" %%V in ('findstr /c:"Include=\"Microsoft.Web.WebView2\"" "%HERE%K-Tech_addons.csproj"') do set "WV2_VERSION=%%V"
if not defined WV2_VERSION (
  echo K-Tech_addons.csproj icinde Microsoft.Web.WebView2 PackageReference surumu bulunamadi.
  exit /b 1
)
set "WV2_NATIVE=%NUGET_ROOT%\microsoft.web.webview2\%WV2_VERSION%\runtimes"

"%MSBUILD%" "%HERE%K-Tech_addons.csproj" /restore /p:Configuration=Release /v:m
if errorlevel 1 exit /b 1
"%MSBUILD%" "%HERE%tests\BridgeTests.csproj" /restore /p:Configuration=Release /v:m
if errorlevel 1 exit /b 1

"%HERE%tests\bin\Release\BridgeTests.exe"
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" exit /b %RC%

for %%A in (x86 x64) do if not exist "%WV2_NATIVE%\win-%%A\native\WebView2Loader.dll" (
  echo WebView2Loader.dll bulunamadi: "%WV2_NATIVE%\win-%%A\native" ^(Microsoft.Web.WebView2 %WV2_VERSION% paketi geri yuklenmedi mi?^)
  exit /b 1
)

if exist "%DIST%" rmdir /s /q "%DIST%"
mkdir "%DIST%\x86" "%DIST%\x64"
copy /y "%OUT%\K-Tech_addons-AddIn-packed.xll" "%DIST%\" >nul || exit /b 1
copy /y "%OUT%\K-Tech_addons-AddIn64-packed.xll" "%DIST%\" >nul || exit /b 1
copy /y "%WV2_NATIVE%\win-x86\native\WebView2Loader.dll" "%DIST%\x86\" >nul || exit /b 1
copy /y "%WV2_NATIVE%\win-x64\native\WebView2Loader.dll" "%DIST%\x64\" >nul || exit /b 1
copy /y "%HERE%kur.bat" "%DIST%\" >nul || exit /b 1
copy /y "%HERE%kaldir.bat" "%DIST%\" >nul || exit /b 1
copy /y "%HERE%OKUBENI.txt" "%DIST%\" >nul || exit /b 1
copy /y "%HERE%guncelle.ps1" "%DIST%\" >nul || exit /b 1

rem ---- Signing (optional, see the top)
set "SIGNARGS="
if defined KTECH_SIGN_PFX set "SIGNARGS=/f "%KTECH_SIGN_PFX%""
if defined KTECH_SIGN_PFX if defined KTECH_SIGN_PFX_PASSWORD set "SIGNARGS=%SIGNARGS% /p "%KTECH_SIGN_PFX_PASSWORD%""
if not defined SIGNARGS if defined KTECH_SIGN_SHA1 set "SIGNARGS=/sha1 %KTECH_SIGN_SHA1%"
if not defined SIGNARGS (
  echo UYARI: Imza sertifikasi verilmedi ^(KTECH_SIGN_PFX / KTECH_SIGN_SHA1^): XLL dosyalari imzasiz.
  goto :signed
)
set "SIGNTOOL="
for /f "delims=" %%S in ('dir /b /s "%ProgramFiles(x86)%\Windows Kits\10\bin\signtool.exe" 2^>nul ^| findstr /i "\\x64\\"') do set "SIGNTOOL=%%S"
if not defined SIGNTOOL (
  echo signtool.exe bulunamadi ^(Windows SDK^).
  exit /b 1
)
if not defined KTECH_SIGN_TIMESTAMP set "KTECH_SIGN_TIMESTAMP=http://timestamp.digicert.com"
for %%X in ("%DIST%\K-Tech_addons-AddIn-packed.xll" "%DIST%\K-Tech_addons-AddIn64-packed.xll") do (
  "%SIGNTOOL%" sign %SIGNARGS% /fd SHA256 /tr "%KTECH_SIGN_TIMESTAMP%" /td SHA256 /d "K-Tech_addons" "%%~X" || exit /b 1
)
echo XLL dosyalari imzalandi.
:signed

rem The download the viewer offers (GET /addin/K-Tech_addons.zip): dist\ as it is, kept in the repository.
rem version.txt next to it (GET /addin/version.txt) is what the viewer compares the running add-in with.
set "ZIPDIR=%HERE%..\viewer\addin\dist"
set "ZIP=%ZIPDIR%\K-Tech_addons.zip"
if not exist "%ZIPDIR%" mkdir "%ZIPDIR%"
if exist "%ZIP%" del /q "%ZIP%"
>"%ZIPDIR%\version.txt" echo %VERSION%
rem Windows' own bsdtar (not Git's GNU tar): -a picks ZIP from the extension and names entries with "/".
"%SystemRoot%\System32\tar.exe" -a -c -f "%ZIP%" -C "%DIST%" * || exit /b 1

echo.
echo dist:
dir /s /b "%DIST%"
echo zip: "%ZIP%" ^(version %VERSION%^)
exit /b 0
