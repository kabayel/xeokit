@echo off
rem Installs the XKT Excel add-in (XLL) for the current user:  kur.bat [server-address]
rem Copies this folder to %LOCALAPPDATA%\K-Tech_addons, names the XLLs K-Tech_addons.xll / K-Tech_addons64.xll, adds the one that
rem matches Office's bitness to Excel's add-in list (the first missing name in the run OPEN, OPEN1, OPEN2 ...) and, when an address is
rem given, stores it as the add-in's server address.  It changes no security setting: a Mark-of-the-Web or the signature
rem notice is reported with the manual steps (OKUBENI.txt), never removed or bypassed.  It refuses to run while Excel is
rem open, because Excel rewrites its add-in list when it closes and would drop the new entry.
rem An older install is migrated: its settings key HKCU\Software\Xkt\ExcelAddin is copied to HKCU\Software\K-Tech_addons and
rem removed, its WebView2 session folder is moved, its folder %LOCALAPPDATA%\XktExcelAddin is deleted, and its entry in Excel's
rem add-in list is rewritten to the new file (an entry that already points at the new file is left alone).
rem For tests: XKT_OPTIONS_KEY (Excel's Options key), XKT_INSTALL_DIR, XKT_SETTINGS_KEY, XKT_OLD_INSTALL_DIR, XKT_OLD_SETTINGS_KEY, XKT_PLATFORM (x86/x64), XKT_DRYRUN=1 (every
rem write is printed as "DRYRUN: <command>" instead; reads still run; an open Excel is reported but not refused),
rem XKT_EXCEL_RUNNING=1 / 0 (Excel counts as open / closed instead of asking tasklist).
setlocal
for /f "tokens=2 delims=:" %%C in ('chcp') do set "OLDCP=%%C"
chcp 65001 >nul
set "RC=0"
set "SRC=%~dp0"
set "URL=%~1"
set "KEY=%XKT_OPTIONS_KEY%"
if not defined KEY set "KEY=HKCU\Software\Microsoft\Office\16.0\Excel\Options"
set "DEST=%XKT_INSTALL_DIR%"
if not defined DEST set "DEST=%LOCALAPPDATA%\K-Tech_addons"
set "OLDDEST=%XKT_OLD_INSTALL_DIR%"
if not defined OLDDEST set "OLDDEST=%LOCALAPPDATA%\XktExcelAddin"
set "SETKEY=%XKT_SETTINGS_KEY%"
if not defined SETKEY set "SETKEY=HKCU\Software\K-Tech_addons"
set "OLDSETKEY=%XKT_OLD_SETTINGS_KEY%"
if not defined OLDSETKEY set "OLDSETKEY=HKCU\Software\Xkt\ExcelAddin"
set "DO=" & set "QUIET=>nul"
if "%XKT_DRYRUN%"=="1" (set "DO=echo DRYRUN:" & set "QUIET=")

echo XKT Excel eklentisi kuruluyor...
for %%F in ("K-Tech_addons-AddIn-packed.xll" "K-Tech_addons-AddIn64-packed.xll" "x86\WebView2Loader.dll" "x64\WebView2Loader.dll") do (
  if not exist "%SRC%%%~F" goto :fail_src
)

rem ---- Excel must be closed: it rewrites the OPEN, OPEN1 ... run on exit, so an entry written now would be lost
set "EXCELOPEN=%XKT_EXCEL_RUNNING%"
if not defined EXCELOPEN (
  tasklist /fi "imagename eq EXCEL.EXE" /nh 2>nul | findstr /i "EXCEL.EXE" >nul && set "EXCELOPEN=1"
)
if "%EXCELOPEN%"=="1" (
  echo HATA: Excel açık. Excel'i kapatıp kur.bat'ı yeniden çalıştırın.
  if not "%XKT_DRYRUN%"=="1" (set "RC=1" & goto :done)
)

rem ---- Office bitness: XKT_PLATFORM, else Click-to-Run's Platform, else a 64-bit EXCEL.EXE under Program Files
set "PLATFORM=%XKT_PLATFORM%"
if not defined PLATFORM for /f "tokens=3" %%P in ('reg query "HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" /v Platform 2^>nul') do set "PLATFORM=%%P"
if not defined PLATFORM if exist "%ProgramW6432%\Microsoft Office\root\Office16\EXCEL.EXE" set "PLATFORM=x64"
if not defined PLATFORM if exist "%ProgramW6432%\Microsoft Office\Office16\EXCEL.EXE" set "PLATFORM=x64"
if not defined PLATFORM set "PLATFORM=x86"
if /i "%PLATFORM%"=="x64" (set "XLL=%DEST%\K-Tech_addons64.xll") else set "XLL=%DEST%\K-Tech_addons.xll"

rem ---- Files
%DO% xcopy "%SRC%*" "%DEST%" /Y /I /E /Q %QUIET% || goto :fail_copy
%DO% move /y "%DEST%\K-Tech_addons-AddIn-packed.xll" "%DEST%\K-Tech_addons.xll" %QUIET% || goto :fail_copy
%DO% move /y "%DEST%\K-Tech_addons-AddIn64-packed.xll" "%DEST%\K-Tech_addons64.xll" %QUIET% || goto :fail_copy

rem ---- An older install (XktExcelAddin): keep the pane's login session, then remove the folder; copy its settings once
if exist "%OLDDEST%\" (
  if exist "%OLDDEST%\WebView2\" if not exist "%DEST%\WebView2\" %DO% move "%OLDDEST%\WebView2" "%DEST%\WebView2" %QUIET%
  %DO% rmdir /s /q "%OLDDEST%"
  echo Eski kurulum klasörü kaldırıldı: "%OLDDEST%"
)
reg query "%OLDSETKEY%" >nul 2>&1 && (
  reg query "%SETKEY%" >nul 2>&1 || (
    %DO% reg copy "%OLDSETKEY%" "%SETKEY%" /s /f %QUIET% || goto :fail_reg
    echo Eski ayarlar taşındı: "%OLDSETKEY%" ^> "%SETKEY%"
  )
  %DO% reg delete "%OLDSETKEY%" /f %QUIET%
)

rem ---- Excel's add-in list is the unbroken run OPEN, OPEN1, OPEN2 ... (Excel stops at the first missing name):
rem      already in it (EXACT), an older/other copy of ours (STALE: rewritten in place), or the first missing name
set "SLOT=" & set "EXACT=" & set "STALE="
set /a I=0
:scan
if %I% GTR 200 goto :fail_full
call :name %I%
reg query "%KEY%" /v %N% >nul 2>&1
if errorlevel 1 (set "SLOT=%N%" & goto :scanned)
rem the value compared in batch (findstr cannot match non-ASCII user names in a path)
set "CUR="
for /f "tokens=1,2,*" %%A in ('reg query "%KEY%" /v %N% 2^>nul') do if /i "%%A"=="%N%" set "CUR=%%C"
set "CUR=%CUR:"=%"
if /i "%CUR%"=="/R %XLL%" (
  if not defined EXACT set "EXACT=%N%"
) else (
  reg query "%KEY%" /v %N% 2>nul | findstr /i /c:"XktExcelAddin" /c:"K-Tech_addons" >nul
  if not errorlevel 1 if not defined STALE set "STALE=%N%"
)
set /a I+=1
goto :scan
:scanned
if defined EXACT (
  set "REGMSG=zaten kayıtlı (%EXACT%)"
  echo Excel eklenti listesinde zaten kayıtlı: %EXACT%
  goto :url
)
if defined STALE set "SLOT=%STALE%"
set DATA=/R "%XLL%"
setlocal EnableDelayedExpansion
%DO% reg add "!KEY!" /v !SLOT! /t REG_SZ /d "!DATA:"=\"!" /f %QUIET% || (endlocal & goto :fail_reg)
endlocal
if defined STALE (set "REGMSG=%SLOT% değeri güncellendi") else set "REGMSG=%SLOT% değerine eklendi"

rem ---- Server address (optional)
:url
set "URLMSG=değiştirilmedi"
if not defined URL goto :checks
rem http:// or https:// and then a host: not empty, not starting with / : ? # (the add-in checks the address again)
set "URLOK=" & set "REST=" & set "FIRST="
if /i "%URL:~0,7%"=="http://" set "REST=%URL:~7%"
if /i "%URL:~0,8%"=="https://" set "REST=%URL:~8%"
if defined REST set "FIRST=%REST:~0,1%"
if defined REST set "URLOK=1"
if "%FIRST%"=="/" set "URLOK="
if "%FIRST%"==":" set "URLOK="
if "%FIRST%"=="?" set "URLOK="
if "%FIRST%"=="#" set "URLOK="
if not defined URLOK (
  echo UYARI: Sunucu adresi http:// veya https:// ile başlamalı ve bir sunucu adı içermeli; saklanmadı.
  set "URLMSG=geçersiz, saklanmadı"
  goto :checks
)
%DO% reg add "%SETKEY%" /v ServerUrl /t REG_SZ /d "%URL%" /f %QUIET% || goto :fail_reg
set "URLMSG=saklandı"

rem ---- Checks that only produce messages
:checks
set "WV2="
for %%K in ("HKLM\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}" "HKLM\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}" "HKCU\Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}") do (
  reg query %%K /v pv >nul 2>&1 && set "WV2=1"
)
set "MOTW="
call :motw "%SRC%K-Tech_addons-AddIn-packed.xll"
call :motw "%SRC%K-Tech_addons-AddIn64-packed.xll"

echo.
echo ===== Özet =====
echo Kurulum klasörü: "%DEST%"
echo Eklenti (%PLATFORM%): "%XLL%"
echo Excel eklenti listesi: %REGMSG%
if defined URL echo Sunucu adresi: %URLMSG%
if not defined URL echo Sunucu adresi: %URLMSG% ^(Excel'de Model sekmesi ^> Sunucu adresi ile girilebilir^)
if not defined WV2 echo UYARI: Microsoft Edge WebView2 Runtime bulunamadı. Buradan kurun: https://go.microsoft.com/fwlink/p/?LinkId=2124703
if not defined MOTW goto :notice
echo.
echo UYARI: Dosyalar internetten indirilmiş olarak işaretli. Excel engelli bir eklentiyi yüklemez.
echo   Her iki XLL dosyası için: dosyaya sağ tıklayın ^> Özellikler ^> "Engellemeyi kaldır" kutusunu işaretleyin ^> Tamam
echo     "%DEST%\K-Tech_addons.xll"
echo     "%DEST%\K-Tech_addons64.xll"
echo   Ya da ZIP dosyasında aynı işlemi yapıp ZIP'i yeniden açın ve kur.bat'ı yeniden çalıştırın.
:notice
echo.
echo NOT: Eklenti imzasızdır. Excel açılışta "Kullanılabilir dijital imza yok" diye bir güvenlik bildirimi
echo   gösterirse "Bu eklentiyi yalnızca bu oturum için etkinleştir" seçeneğiyle açılır. Bildirimin her
echo   açılışta çıkmaması için kurulum klasörünü Güvenilen Konum olarak ekleyin: Dosya ^> Seçenekler ^>
echo   Güven Merkezi ^> Güven Merkezi Ayarları ^> Güvenilen Konumlar ^> Yeni konum ekle ^> "%DEST%"
echo Kaldırmak için: "%DEST%\kaldir.bat"
goto :done

:fail_src
echo HATA: Bu klasörde eklenti dosyaları eksik. ZIP'in tamamını bir klasöre açıp kur.bat'ı oradan çalıştırın.
set "RC=1" & goto :done
:fail_copy
echo HATA: Dosyalar "%DEST%" klasörüne kopyalanamadı. Excel açıksa kapatıp yeniden deneyin.
set "RC=1" & goto :done
:fail_full
echo HATA: Excel eklenti listesi çok uzun (200'den fazla OPEN değeri). Excel'de kullanılmayan eklentileri kaldırın.
set "RC=1" & goto :done
:fail_reg
echo HATA: Kayıt defterine yazılamadı.
set "RC=1" & goto :done

:done
chcp %OLDCP% >nul
if "%~1"=="" if not defined XKT_DRYRUN pause
endlocal & exit /b %RC%

rem ---- call :name <n>: N = OPEN (n=0) or OPENn
:name
if "%1"=="0" (set "N=OPEN") else set "N=OPEN%1"
exit /b 0

rem ---- call :motw <file>: sets MOTW when the file carries a Zone.Identifier stream (read only)
:motw
dir /r "%~1" 2>nul | findstr /i /c:":Zone.Identifier" >nul && set "MOTW=1"
exit /b 0
