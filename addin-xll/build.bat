@echo off
rem Builds the XKT Excel add-in (XLL) and its tests, runs the tests, and collects the output in addin-xll\dist\.
rem Callable from any directory.  Needs only VS Build Tools (MSBuild) and access to nuget.org.
setlocal
set "HERE=%~dp0"
set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
set "NUGET_ROOT=%NUGET_PACKAGES%"
if "%NUGET_ROOT%"=="" set "NUGET_ROOT=%USERPROFILE%\.nuget\packages"
set "OUT=%HERE%bin\Release"
set "DIST=%HERE%dist"

if not exist "%MSBUILD%" (
  echo MSBuild bulunamadi: "%MSBUILD%"
  exit /b 1
)

rem WebView2Loader.dll comes from the NuGet package the project references: its version is read from XktAddin.csproj
rem (the 4th "-separated field of the PackageReference line), so the two never drift apart.
set "WV2_VERSION="
for /f tokens^=4^ delims^=^" %%V in ('findstr /c:"Include=\"Microsoft.Web.WebView2\"" "%HERE%XktAddin.csproj"') do set "WV2_VERSION=%%V"
if not defined WV2_VERSION (
  echo XktAddin.csproj icinde Microsoft.Web.WebView2 PackageReference surumu bulunamadi.
  exit /b 1
)
set "WV2_NATIVE=%NUGET_ROOT%\microsoft.web.webview2\%WV2_VERSION%\runtimes"

"%MSBUILD%" "%HERE%XktAddin.csproj" /restore /p:Configuration=Release /v:m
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
copy /y "%OUT%\XktAddin-AddIn-packed.xll" "%DIST%\" >nul || exit /b 1
copy /y "%OUT%\XktAddin-AddIn64-packed.xll" "%DIST%\" >nul || exit /b 1
copy /y "%WV2_NATIVE%\win-x86\native\WebView2Loader.dll" "%DIST%\x86\" >nul || exit /b 1
copy /y "%WV2_NATIVE%\win-x64\native\WebView2Loader.dll" "%DIST%\x64\" >nul || exit /b 1
copy /y "%HERE%kur.bat" "%DIST%\" >nul || exit /b 1
copy /y "%HERE%kaldir.bat" "%DIST%\" >nul || exit /b 1
copy /y "%HERE%OKUBENI.txt" "%DIST%\" >nul || exit /b 1

rem The download the viewer offers (GET /addin/xkt-excel-eklentisi.zip): dist\ as it is, kept in the repository.
set "ZIPDIR=%HERE%..\viewer\addin\dist"
set "ZIP=%ZIPDIR%\xkt-excel-eklentisi.zip"
if not exist "%ZIPDIR%" mkdir "%ZIPDIR%"
if exist "%ZIP%" del /q "%ZIP%"
rem Windows' own bsdtar (not Git's GNU tar): -a picks ZIP from the extension and names entries with "/".
"%SystemRoot%\System32\tar.exe" -a -c -f "%ZIP%" -C "%DIST%" * || exit /b 1

echo.
echo dist:
dir /s /b "%DIST%"
echo zip: "%ZIP%"
exit /b 0
