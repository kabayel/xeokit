@echo off
rem Removes the XKT Excel add-in (XLL) for the current user: deletes its entry from Excel's add-in list (OPEN, OPEN1 ...
rem OPEN9), moves the later entries down one place so the list has no gap (Excel stops reading at the first missing
rem OPENn), and deletes %LOCALAPPDATA%\XktExcelAddin.  The server address (HKCU\Software\Xkt\ExcelAddin) is kept.
rem For tests: XKT_OPTIONS_KEY, XKT_INSTALL_DIR, XKT_DRYRUN=1 (every write is printed as "DRYRUN: <command>").
setlocal
for /f "tokens=2 delims=:" %%C in ('chcp') do set "OLDCP=%%C"
chcp 65001 >nul
set "RC=0"
set "KEY=%XKT_OPTIONS_KEY%"
if not defined KEY set "KEY=HKCU\Software\Microsoft\Office\16.0\Excel\Options"
set "DEST=%XKT_INSTALL_DIR%"
if not defined DEST set "DEST=%LOCALAPPDATA%\XktExcelAddin"
set "DO=" & set "QUIET=>nul"
if "%XKT_DRYRUN%"=="1" (set "DO=echo DRYRUN:" & set "QUIET=")

echo XKT Excel eklentisi kaldırılıyor...
tasklist /fi "imagename eq EXCEL.EXE" /nh 2>nul | findstr /i "EXCEL.EXE" >nul
if errorlevel 1 goto :registry
echo UYARI: Excel açık. Excel kapanırken eklenti listesini yeniden yazar; önce Excel'i kapatın.
if not "%XKT_DRYRUN%"=="1" (set "RC=1" & goto :done)

rem ---- Excel's add-in list: delete our OPENn, then move every later OPENm to OPEN(m-1)
:registry
set "MATCH="
for /l %%I in (0,1,9) do call :probe %%I
if not defined MATCH (
  echo Excel eklenti listesinde kayıt yok.
  goto :folder
)
call :name %MATCH%
%DO% reg delete "%KEY%" /v %N% /f %QUIET% || goto :fail_reg
echo Excel eklenti listesinden silindi: %N%
set /a I=MATCH+1
:shift
if %I% GTR 9 goto :folder
call :name %I%
set "FROM=%N%"
set /a J=I-1
call :name %J%
set "DATA="
for /f "tokens=1,2,*" %%A in ('reg query "%KEY%" /v %FROM% 2^>nul') do if /i "%%A"=="%FROM%" set "DATA=%%C"
if not defined DATA goto :folder
setlocal EnableDelayedExpansion
%DO% reg add "!KEY!" /v !N! /t REG_SZ /d "!DATA:"=\"!" /f %QUIET% || (endlocal & goto :fail_reg)
endlocal
%DO% reg delete "%KEY%" /v %FROM% /f %QUIET% || goto :fail_reg
set /a I+=1
goto :shift

rem ---- The folder.  This file may be inside it, so the last line first leaves the batch file with "(goto) 2>nul";
rem      the rest of that line still runs, and cmd never has to read this file again once it is gone.
:folder
cd /d "%TEMP%"
echo Sunucu adresi ayarı korundu.
if "%XKT_DRYRUN%"=="1" (
  echo DRYRUN: rmdir /s /q "%DEST%"
  goto :done
)
if not exist "%DEST%\" (
  echo Kurulum klasörü zaten yok: "%DEST%"
  goto :done
)
set "PAUSE=pause"
if defined XKT_DRYRUN set "PAUSE=rem"
(goto) 2>nul & rmdir /s /q "%DEST%" & (if exist "%DEST%\" (echo UYARI: Klasör tamamen silinemedi: "%DEST%") else (echo Kurulum klasörü silindi: "%DEST%")) & chcp %OLDCP% >nul & %PAUSE%

:fail_reg
echo HATA: Kayıt defterine yazılamadı.
set "RC=1"
:done
chcp %OLDCP% >nul
if not defined XKT_DRYRUN pause
endlocal & exit /b %RC%

rem ---- call :name <n>: N = OPEN (n=0) or OPENn
:name
if "%1"=="0" (set "N=OPEN") else set "N=OPEN%1"
exit /b 0

rem ---- call :probe <n>: MATCH = the first n whose value names this add-in's folder
:probe
if defined MATCH exit /b 0
call :name %1
reg query "%KEY%" /v %N% 2>nul | findstr /i "XktExcelAddin" >nul
if not errorlevel 1 set "MATCH=%1"
exit /b 0
