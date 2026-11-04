@echo off
rem Builds the XKT Excel add-in (XLL) and its tests, runs the tests, and collects the output in addin-xll\dist\.
rem Callable from any directory.  Needs only VS Build Tools (MSBuild) and access to nuget.org.
setlocal
set "HERE=%~dp0"
set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
set "NUGET_ROOT=%NUGET_PACKAGES%"
if "%NUGET_ROOT%"=="" set "NUGET_ROOT=%USERPROFILE%\.nuget\packages"
set "WV2_NATIVE=%NUGET_ROOT%\microsoft.web.webview2\1.0.4314.35\runtimes"
set "OUT=%HERE%bin\Release"
set "DIST=%HERE%dist"

if not exist "%MSBUILD%" (
  echo MSBuild bulunamadi: "%MSBUILD%"
  exit /b 1
)

"%MSBUILD%" "%HERE%XktAddin.csproj" /restore /p:Configuration=Release /v:m
if errorlevel 1 exit /b 1
"%MSBUILD%" "%HERE%tests\BridgeTests.csproj" /restore /p:Configuration=Release /v:m
if errorlevel 1 exit /b 1

"%HERE%tests\bin\Release\BridgeTests.exe"
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" exit /b %RC%

if exist "%DIST%" rmdir /s /q "%DIST%"
mkdir "%DIST%\x86" "%DIST%\x64"
copy /y "%OUT%\XktAddin-AddIn-packed.xll" "%DIST%\" >nul || exit /b 1
copy /y "%OUT%\XktAddin-AddIn64-packed.xll" "%DIST%\" >nul || exit /b 1
copy /y "%WV2_NATIVE%\win-x86\native\WebView2Loader.dll" "%DIST%\x86\" >nul || exit /b 1
copy /y "%WV2_NATIVE%\win-x64\native\WebView2Loader.dll" "%DIST%\x64\" >nul || exit /b 1

echo.
echo dist:
dir /s /b "%DIST%"
exit /b 0
