# Tests kur.bat and kaldir.bat in dry-run mode (XKT_DRYRUN=1): every write is only printed, reads still run.
# The Excel add-in list is simulated in HKCU\Software\Xkt\Test\Options (XKT_OPTIONS_KEY); the scripts run from a
# temporary folder whose name has spaces and Turkish letters, beside dummy XLL files.  guncelle.ps1 runs from a staged
# copy there, with Excel simulated (XKT_EXCEL_RUNNING) and the dialog answered by XKT_UPDATE_ANSWER.
# Run: powershell -NoProfile -ExecutionPolicy Bypass -File addin-xll\tests\scripts.test.ps1   (exit code 0 = pass)
$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = Split-Path -Parent $here
$testKey = "HKCU:\Software\Xkt\Test\Options"
$testKeyReg = "HKCU\Software\Xkt\Test\Options"
$work = Join-Path $env:TEMP ("Xkt Kur Testi " + [char]0x00E7 + [char]0x011F + [char]0x00FC + " " + [guid]::NewGuid().ToString("N").Substring(0, 6))
$installDir = Join-Path $work ("Hedef Klas" + [char]0x00F6 + "r\K-Tech_addons")
$oldInstallDir = Join-Path $work "XktExcelAddin"
$settingsKeyReg = "HKCU\Software\Xkt\Test\Settings"
$oldSettingsKeyReg = "HKCU\Software\Xkt\Test\OldSettings"
$failures = 0

function Check([bool]$ok, [string]$what, [string]$output) {
  if ($ok) { Write-Host "  ok    $what" }
  else {
    Write-Host "  FAIL  $what"
    if ($output) { Write-Host ($output -split "`n" | ForEach-Object { "        | $_" } | Out-String) }
    $script:failures++
  }
}

function Reset-Options([hashtable]$values, [string[]]$expand = @()) {
  if (Test-Path $testKey) { Remove-Item $testKey -Recurse -Force }
  New-Item $testKey -Force | Out-Null
  foreach ($k in $values.Keys) {
    $type = if ($expand -contains $k) { "ExpandString" } else { "String" }
    New-ItemProperty -Path $testKey -Name $k -Value $values[$k] -PropertyType $type | Out-Null
  }
}

# OPEN, OPEN1 ... OPEN<n-1>, each naming another add-in (C:\Other\a<i>.xll)
function Other-List([int]$n) {
  $h = @{}
  for ($i = 0; $i -lt $n; $i++) { $h[$(if ($i) { "OPEN$i" } else { "OPEN" })] = "/R `"C:\Other\a$i.xll`"" }
  return $h
}

# The dry-run registry writes in the order they were printed, trailing blanks trimmed
function Reg-Writes([string]$output) {
  @($output -split "`r?`n" | Where-Object { $_ -match '^DRYRUN: reg ' } | ForEach-Object { $_.TrimEnd() })
}

function Snapshot() {
  $p = Get-ItemProperty $testKey
  ($p.PSObject.Properties | Where-Object { $_.Name -like "OPEN*" } | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ";"
}

# Runs a script from the work folder with the test environment and returns its combined output; the exit code is left in
# $script:exitCode.  $envOverride sets more variables (a $null value removes one, e.g. XKT_DRYRUN).  Excel counts as closed
# (XKT_EXCEL_RUNNING=0) unless the override says otherwise, so an Excel open on this machine does not change the results.
function Run([string]$script, [string]$arguments = "", [string]$platform = "x86", [hashtable]$envOverride = @{}) {
  $p = [Diagnostics.Process]::Start((New-Psi "cmd.exe" "/d /c `"`"$(Join-Path $work $script)`" $arguments`"" $platform $envOverride))
  return (Wait-Output $p)
}

# The process settings shared by Run and the guncelle.ps1 runs: the test environment plus $envOverride.
function New-Psi([string]$fileName, [string]$arguments, [string]$platform = "x86", [hashtable]$envOverride = @{}) {
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = $fileName
  $psi.Arguments = $arguments
  $psi.UseShellExecute = $false
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true
  $psi.RedirectStandardInput = $true            # a stray pause reads end-of-file instead of hanging the test
  $psi.StandardOutputEncoding = [Text.Encoding]::UTF8
  $psi.StandardErrorEncoding = [Text.Encoding]::UTF8
  $psi.EnvironmentVariables["XKT_DRYRUN"] = "1"
  $psi.EnvironmentVariables["XKT_OPTIONS_KEY"] = $testKeyReg
  $psi.EnvironmentVariables["XKT_INSTALL_DIR"] = $installDir
  $psi.EnvironmentVariables["XKT_OLD_INSTALL_DIR"] = $oldInstallDir
  $psi.EnvironmentVariables["XKT_SETTINGS_KEY"] = $settingsKeyReg
  $psi.EnvironmentVariables["XKT_OLD_SETTINGS_KEY"] = $oldSettingsKeyReg
  $psi.EnvironmentVariables["XKT_PLATFORM"] = $platform
  $psi.EnvironmentVariables["XKT_EXCEL_RUNNING"] = "0"
  foreach ($k in $envOverride.Keys) {
    if ($null -eq $envOverride[$k]) { $psi.EnvironmentVariables.Remove($k) } else { $psi.EnvironmentVariables[$k] = $envOverride[$k] }
  }
  return $psi
}

# Waits for a process started from New-Psi and returns its combined output; the exit code goes to $script:exitCode.
function Wait-Output([Diagnostics.Process]$p) {
  $p.StandardInput.Close()
  $err = $p.StandardError.ReadToEndAsync()
  $out = $p.StandardOutput.ReadToEnd()
  $p.WaitForExit()
  $script:exitCode = $p.ExitCode
  return ($out + $err.Result)
}

# guncelle.ps1 runs from a staged package (a copy of kur.bat and guncelle.ps1 beside dummy add-in files), as the add-in
# leaves it; its log goes beside the stage folder.  The tests use their own mutex name, so a real helper is never touched.
$updateRoot = Join-Path $work ("G" + [char]0x00FC + "ncelleme")
$stage = Join-Path $updateRoot "1.2.1"
$helperLog = Join-Path $updateRoot "guncelle.log"
$mutexName = "Local\K-Tech_addons-update-test-" + [guid]::NewGuid().ToString("N")
$packageFiles = "K-Tech_addons-AddIn-packed.xll", "K-Tech_addons-AddIn64-packed.xll", "x86\WebView2Loader.dll", "x64\WebView2Loader.dll"

function New-Stage() {
  if (Test-Path $updateRoot) { Remove-Item -LiteralPath $updateRoot -Recurse -Force }
  New-Item -ItemType Directory -Path $stage -Force | Out-Null
  foreach ($f in "kur.bat", "guncelle.ps1") {
    if (Test-Path (Join-Path $src $f)) { Copy-Item (Join-Path $src $f) $stage }
  }
  foreach ($f in $packageFiles) {
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent (Join-Path $stage $f)) | Out-Null
    Set-Content -Path (Join-Path $stage $f) -Value "dummy"
  }
}

# Starts the staged guncelle.ps1; Excel counts as closed and the answer is unset unless $envOverride says otherwise.
function Start-Helper([hashtable]$envOverride = @{}) {
  $all = @{ XKT_UPDATE_MUTEX = $mutexName }
  foreach ($k in $envOverride.Keys) { $all[$k] = $envOverride[$k] }
  $arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $stage "guncelle.ps1")`" -Stage `"$stage`" -Server `"http://sunucu.example:3002`" -Version `"1.2.1`""
  return [Diagnostics.Process]::Start((New-Psi "powershell.exe" $arguments "x86" $all))
}

function Run-Helper([hashtable]$envOverride = @{}) { return (Wait-Output (Start-Helper $envOverride)) }

$writes = '^DRYRUN: '
try {
  New-Item -ItemType Directory -Path $work -Force | Out-Null
  foreach ($f in "kur.bat", "kaldir.bat") {
    if (Test-Path (Join-Path $src $f)) { Copy-Item (Join-Path $src $f) $work }
  }
  foreach ($f in "K-Tech_addons-AddIn-packed.xll", "K-Tech_addons-AddIn64-packed.xll", "x86\WebView2Loader.dll", "x64\WebView2Loader.dll") {
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent (Join-Path $work $f)) | Out-Null
    Set-Content -Path (Join-Path $work $f) -Value "dummy"
  }

  Write-Host "kur.bat: empty list -> OPEN, 32-bit XLL"
  Reset-Options @{}
  $o = Run "kur.bat"
  $ok = ($o -match '(?m)^DRYRUN: xcopy ') -and ($o -match ('(?m)^DRYRUN: reg add "' + [regex]::Escape($testKeyReg) + '" /v OPEN /t REG_SZ /d "/R \\"' + [regex]::Escape($installDir) + '\\K-Tech_addons\.xll\\"" /f'))
  Check $ok "copies and registers OPEN = /R `"<install>\K-Tech_addons.xll`"" $o
  Check ((Snapshot) -eq "") "the test key is still empty (dry run wrote nothing)" $o
  Check (-not (Test-Path $installDir)) "the install folder was not created" $o
  Check (-not ($o -match "Engellemeyi kald")) "no Mark-of-the-Web warning for unmarked files" $o

  Write-Host "kur.bat: OPEN taken -> OPEN1"
  Reset-Options @{ OPEN = '/R "C:\Other\other.xll"' }
  $o = Run "kur.bat"
  Check ($o -match '(?m)^DRYRUN: reg add "[^"]+" /v OPEN1 /t REG_SZ') "registers in OPEN1" $o
  Check ($o -notmatch '(?m)^DRYRUN: reg add "[^"]+" /v OPEN /') "leaves OPEN alone" $o
  Check ((Snapshot) -eq 'OPEN=/R "C:\Other\other.xll"') "OPEN unchanged" $o

  Write-Host "kur.bat: already in OPEN2 -> 'zaten kayitli', no write"
  Reset-Options @{ OPEN = '/R "C:\Other\a.xll"'; OPEN1 = '/R "C:\Other\b.xll"'; OPEN2 = ('/R "' + $installDir + '\K-Tech_addons.xll"') }
  $o = Run "kur.bat"
  Check ($o -match ("zaten kay" + [char]0x0131 + "tl" + [char]0x0131)) "says zaten kayıtlı" $o
  Check ($o -notmatch '(?m)^DRYRUN: reg add') "no reg add" $o

  Write-Host "kur.bat: an older XktAddin.xll entry in OPEN1 -> rewritten in place to the new file"
  Reset-Options @{ OPEN = '/R "C:\Other\a.xll"'; OPEN1 = '/R "C:\Users\x\AppData\Local\XktExcelAddin\XktAddin.xll"'; OPEN2 = '/R "C:\Other\c.xll"' }
  $o = Run "kur.bat"
  $w = @(Reg-Writes $o)
  Check ($w.Count -eq 1 -and $w[0] -match ('^DRYRUN: reg add "[^"]+" /v OPEN1 /t REG_SZ /d "/R \\"' + [regex]::Escape($installDir) + '\\K-Tech_addons\.xll\\"" /f$')) "rewrites OPEN1, nothing else" $o
  Check ($o -match ("de" + [char]0x011F + "eri g" + [char]0x00FC + "ncellendi")) "says güncellendi" $o

  Write-Host "kur.bat: 32-bit entry, 64-bit Office -> the entry is rewritten to the 64-bit file"
  Reset-Options @{ OPEN = ('/R "' + $installDir + '\K-Tech_addons.xll"') }
  $o = Run "kur.bat" "" "x64"
  $w = @(Reg-Writes $o)
  Check ($w.Count -eq 1 -and $w[0] -match '/v OPEN /t REG_SZ /d "/R \\"[^"]*\\K-Tech_addons64\.xll\\"" /f$') "rewrites OPEN to K-Tech_addons64.xll" $o

  Write-Host "kur.bat: older install (folder + settings key) -> session moved, folder removed, settings copied then removed"
  Reset-Options @{}
  New-Item -ItemType Directory -Path (Join-Path $oldInstallDir "WebView2") -Force | Out-Null
  New-Item "HKCU:\Software\Xkt\Test\OldSettings" -Force | Out-Null
  New-ItemProperty -Path "HKCU:\Software\Xkt\Test\OldSettings" -Name ServerUrl -Value "http://eski:3002" -PropertyType String | Out-Null
  $o = Run "kur.bat"
  Check ($o -match ('(?m)^DRYRUN: move "' + [regex]::Escape($oldInstallDir) + '\\WebView2" "' + [regex]::Escape($installDir) + '\\WebView2"')) "moves the WebView2 session folder" $o
  Check ($o -match ('(?m)^DRYRUN: rmdir /s /q "' + [regex]::Escape($oldInstallDir) + '"')) "removes the old folder" $o
  Check ($o -match ('(?m)^DRYRUN: reg copy "' + [regex]::Escape($oldSettingsKeyReg) + '" "' + [regex]::Escape($settingsKeyReg) + '" /s /f')) "copies the settings key" $o
  Check ($o -match ('(?m)^DRYRUN: reg delete "' + [regex]::Escape($oldSettingsKeyReg) + '" /f')) "deletes the old settings key" $o
  Check ((Test-Path $oldInstallDir) -and (Test-Path "HKCU:\Software\Xkt\Test\OldSettings")) "dry run left both in place" $o

  Write-Host "kaldir.bat: an older install folder is removed too"
  Reset-Options @{}
  $o = Run "kaldir.bat"
  Check ($o -match ('(?m)^DRYRUN: rmdir /s /q "' + [regex]::Escape($oldInstallDir) + '"')) "removes the old folder" $o
  Remove-Item -LiteralPath $oldInstallDir -Recurse -Force
  Remove-Item "HKCU:\Software\Xkt\Test\OldSettings" -Force

  Write-Host "kur.bat: XKT_PLATFORM=x64 -> 64-bit XLL"
  Reset-Options @{}
  $o = Run "kur.bat" "" "x64"
  Check ($o -match '(?m)^DRYRUN: reg add "[^"]+" /v OPEN /t REG_SZ /d "/R \\"[^"]*\\K-Tech_addons64\.xll\\"" /f') "registers K-Tech_addons64.xll" $o

  Write-Host "kur.bat: server address argument"
  Reset-Options @{}
  $o = Run "kur.bat" "http://sunucu.example:3002"
  Check ($o -match '(?m)^DRYRUN: reg add "HKCU\\Software\\Xkt\\Test\\Settings" /v ServerUrl /t REG_SZ /d "http://sunucu\.example:3002" /f') "stores ServerUrl" $o
  Check (-not (Test-Path "HKCU:\Software\Xkt\Test\Settings")) "the settings key was not created (dry run)" $o
  $o = Run "kur.bat" "https://sunucu:8443/"
  Check ($o -match '(?m)^DRYRUN: reg add "HKCU\\Software\\Xkt\\Test\\Settings" /v ServerUrl /t REG_SZ /d "https://sunucu:8443/" /f') "stores https://sunucu:8443/" $o
  foreach ($bad in "http://", "http:///path", "ftp://x", "sunucu", "https://:8443") {
    $o = Run "kur.bat" $bad
    Check (($o -notmatch 'ServerUrl') -and ($o -match "saklanmad")) "does not store $bad" $o
  }

  Write-Host "kur.bat: Excel open -> refuses before copying or registering anything"
  Reset-Options @{}
  $o = Run "kur.bat" "" "x86" @{ XKT_DRYRUN = $null; XKT_EXCEL_RUNNING = "1" }
  Check (($o -match ("HATA: Excel a" + [char]0x00E7 + "ık\. Excel'i kapat")) -and $script:exitCode -eq 1) "says HATA: Excel açık and exits with 1" $o
  Check ($o -notmatch 'DRYRUN') "it was a real run (no dry-run output)" $o
  Check ((Snapshot) -eq "") "the add-in list is unchanged" $o
  Check (-not (Test-Path $installDir)) "nothing was copied" $o
  $o = Run "kur.bat" "" "x86" @{ XKT_EXCEL_RUNNING = "1" }
  Check (($o -match "HATA: Excel a") -and ($o -match '(?m)^DRYRUN: reg add "[^"]+" /v OPEN /t REG_SZ')) "dry run with Excel open reports it and still prints the writes" $o

  Write-Host "kur.bat: Mark-of-the-Web -> manual unblock instructions"
  Reset-Options @{}
  Set-Content -Path (Join-Path $work "K-Tech_addons-AddIn-packed.xll") -Stream Zone.Identifier -Value "[ZoneTransfer]`r`nZoneId=3"
  $o = Run "kur.bat"
  Check (($o -match "Engellemeyi kald") -and ($o -match "zellikler")) "prints the Özellikler / Engellemeyi kaldır steps" $o
  Check ($o -match "Güvenilen Konumlar") "prints the Trusted Location steps" $o
  $stream = Get-Item -LiteralPath (Join-Path $work "K-Tech_addons-AddIn-packed.xll") -Stream Zone.Identifier -ErrorAction SilentlyContinue
  Check ($null -ne $stream) "the Zone.Identifier stream is left in place" $o

  Write-Host "kaldir.bat: OPEN1 is ours -> delete OPEN1, move OPEN2 down"
  Reset-Options @{ OPEN = '/R "C:\Other\a.xll"'; OPEN1 = '/R "C:\Users\x\AppData\Local\XktExcelAddin\K-Tech_addons.xll"'; OPEN2 = '/R "C:\Other Dir\c.xll"' }
  $before = Snapshot
  $o = Run "kaldir.bat"
  Check ($o -match '(?m)^DRYRUN: reg delete "[^"]+" /v OPEN1 /f') "deletes OPEN1" $o
  Check ($o -match '(?m)^DRYRUN: reg add "[^"]+" /v OPEN1 /t REG_SZ /d "/R \\"C:\\Other Dir\\c\.xll\\"" /f') "moves OPEN2 to OPEN1" $o
  Check ($o -match '(?m)^DRYRUN: reg delete "[^"]+" /v OPEN2 /f') "deletes the old OPEN2" $o
  Check ($o -notmatch '(?m)^DRYRUN: reg delete "[^"]+" /v OPEN /f') "leaves OPEN alone" $o
  Check ($o -match ('(?m)^DRYRUN: rmdir /s /q "' + [regex]::Escape($installDir) + '"')) "removes the install folder" $o
  Check ($o -notmatch 'ServerUrl') "keeps ServerUrl" $o
  Check ((Snapshot) -eq $before) "the test key is unchanged (dry run wrote nothing)" $o

  Write-Host "kur.bat: 12 add-ins (OPEN ... OPEN11) -> OPEN12"
  Reset-Options (Other-List 12)
  $o = Run "kur.bat"
  $w = @(Reg-Writes $o)
  Check ($w.Count -eq 1 -and $w[0] -match '^DRYRUN: reg add "[^"]+" /v OPEN12 /t REG_SZ /d "/R \\"[^"]*\\K-Tech_addons\.xll\\"" /f$') "registers in OPEN12" $o

  Write-Host "kur.bat: already in OPEN10 -> 'zaten kayitli', no write"
  $list = Other-List 12
  $list["OPEN10"] = '/R "' + $installDir + '\K-Tech_addons.xll"'
  Reset-Options $list
  $o = Run "kur.bat"
  Check (($o -match ("zaten kay" + [char]0x0131 + "tl" + [char]0x0131 + ": OPEN10")) -and @(Reg-Writes $o).Count -eq 0) "finds OPEN10, writes nothing" $o

  Write-Host "kaldir.bat: 12 add-ins, ours at OPEN3, OPEN5 is REG_EXPAND_SZ -> OPEN4..OPEN11 move down, OPEN11 deleted"
  $list = Other-List 12
  $list["OPEN3"] = '/R "C:\Users\x\AppData\Local\XktExcelAddin\K-Tech_addons.xll"'
  $list["OPEN5"] = '/R "%APPDATA%\Other\a5.xll"'
  Reset-Options $list @("OPEN5")
  $before = Snapshot
  $o = Run "kaldir.bat"
  $expected = @("DRYRUN: reg delete `"$testKeyReg`" /v OPEN3 /f")
  for ($m = 4; $m -le 11; $m++) {
    $type = if ($m -eq 5) { "REG_EXPAND_SZ" } else { "REG_SZ" }
    $dir = if ($m -eq 5) { "%APPDATA%\Other" } else { "C:\Other" }
    $expected += "DRYRUN: reg add `"$testKeyReg`" /v OPEN$($m - 1) /t $type /d `"/R \`"$dir\a$m.xll\`"`" /f"
    $expected += "DRYRUN: reg delete `"$testKeyReg`" /v OPEN$m /f"
  }
  $w = @(Reg-Writes $o)
  Check (($w -join "`n") -eq ($expected -join "`n")) "deletes OPEN3, moves OPEN4..OPEN11 down one (types kept), deletes OPEN11" ($o + "`n--- expected:`n" + ($expected -join "`n"))
  Check ((Snapshot) -eq $before) "the test key is unchanged (dry run wrote nothing)" $o

  Write-Host "kaldir.bat: nothing registered"
  Reset-Options @{ OPEN = '/R "C:\Other\a.xll"' }
  $o = Run "kaldir.bat"
  Check ($o -notmatch '(?m)^DRYRUN: reg ') "no registry write" $o

  Write-Host "guncelle.ps1: Excel closed, answer no -> stage deleted, kur.bat not run, exit 0"
  New-Stage
  Reset-Options @{}
  $o = Run-Helper @{ XKT_UPDATE_ANSWER = "no" }
  Check ($script:exitCode -eq 0) "exits with 0" $o
  Check (-not (Test-Path $stage)) "the stage folder is deleted" $o
  Check (($o -notmatch 'DRYRUN') -and ($o -notmatch 'kuruluyor')) "kur.bat did not run" $o

  Write-Host "guncelle.ps1: answer yes (kur.bat dry run) -> kur.bat runs from the stage with the server address, exit 0"
  New-Stage
  Reset-Options @{}
  $o = Run-Helper @{ XKT_UPDATE_ANSWER = "yes" }
  Check ($script:exitCode -eq 0) "exits with 0" $o
  Check ($o -match ('(?m)^DRYRUN: xcopy "' + [regex]::Escape($stage) + '\\\*" "' + [regex]::Escape($installDir) + '"')) "kur.bat copies from the stage" $o
  Check ($o -match '(?m)^DRYRUN: reg add "HKCU\\Software\\Xkt\\Test\\Settings" /v ServerUrl /t REG_SZ /d "http://sunucu\.example:3002" /f') "kur.bat got the server address" $o
  Check ((Snapshot) -eq "") "the add-in list is unchanged (dry run)" $o
  Check (-not (Test-Path $stage)) "the stage folder is deleted after the install" $o
  $log = if (Test-Path -LiteralPath $helperLog) { Get-Content -Raw -LiteralPath $helperLog -Encoding UTF8 } else { "" }
  Check ($log -match 'DRYRUN: reg add') "the log beside the stage holds kur.bat's output" $log
  Check ($o -match [regex]::Escape($helperLog)) "the result names the log" $o

  Write-Host "guncelle.ps1: answer yes, kur.bat fails -> exit 1, the stage is kept"
  New-Stage
  Remove-Item -LiteralPath (Join-Path $stage "x64\WebView2Loader.dll")
  $o = Run-Helper @{ XKT_UPDATE_ANSWER = "yes" }
  Check ($script:exitCode -eq 1) "exits with 1" $o
  Check (($o -match 'HATA: Bu klas') -and ($o -match [regex]::Escape($helperLog))) "shows kur.bat's error and the log" $o
  Check (Test-Path $stage) "the stage folder is kept" $o

  Write-Host "guncelle.ps1: Excel stays open -> gives up, exit 2"
  New-Stage
  $o = Run-Helper @{ XKT_UPDATE_ANSWER = "yes"; XKT_EXCEL_RUNNING = "1"; XKT_UPDATE_POLL_MS = "50"; XKT_UPDATE_MAX_MS = "1000" }
  Check ($script:exitCode -eq 2) "exits with 2" $o
  Check ($o -notmatch 'DRYRUN') "kur.bat did not run" $o

  Write-Host "guncelle.ps1: a second helper while the first waits -> exit 0 at once"
  New-Stage
  $first = Start-Helper @{ XKT_UPDATE_ANSWER = "yes"; XKT_EXCEL_RUNNING = "1"; XKT_UPDATE_POLL_MS = "50"; XKT_UPDATE_MAX_MS = "8000" }
  $m = $null
  $deadline = [DateTime]::Now.AddSeconds(20)
  while (-not [Threading.Mutex]::TryOpenExisting($mutexName, [ref]$m) -and -not $first.HasExited -and [DateTime]::Now -lt $deadline) { Start-Sleep -Milliseconds 100 }
  if ($m) { $m.Dispose() }
  Check (-not $first.HasExited) "the first helper is waiting" ""
  $o = Run-Helper @{ XKT_UPDATE_ANSWER = "yes" }
  Check ($script:exitCode -eq 0) "the second exits with 0" $o
  Check ($o -notmatch 'DRYRUN') "the second did not run kur.bat" $o
  Check ((-not $first.HasExited) -and (Test-Path $stage)) "the first is still waiting, the stage is still there" $o
  $o1 = Wait-Output $first
  Check ($script:exitCode -eq 2) "the first gives up later (exit 2)" $o1

  Write-Host "guncelle.ps1: encoding"
  $bytes = if (Test-Path (Join-Path $src "guncelle.ps1")) { [IO.File]::ReadAllBytes((Join-Path $src "guncelle.ps1")) } else { @() }
  Check ($bytes.Count -gt 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) "UTF-8 with BOM (Windows PowerShell 5.1 reads the Turkish text)" ""

  Write-Host "kur.bat: no security changes"
  $text = Get-Content -Raw -LiteralPath (Join-Path $src "kur.bat") -ErrorAction SilentlyContinue
  Check ($null -ne $text -and $text -notmatch 'Unblock-File' -and $text -notmatch '(?i)Trusted Locations|\\Security\\|Zone\.Identifier"?\s*$') "kur.bat has no Unblock-File, Trust Center or stream removal" ""
} finally {
  if ($first -and -not $first.HasExited) { $first.Kill(); $first.WaitForExit() }   # this test's own helper, never Excel
  if (Test-Path $testKey) { Remove-Item $testKey -Recurse -Force }
  if ((Test-Path "HKCU:\Software\Xkt\Test") -and -not (Get-ChildItem "HKCU:\Software\Xkt\Test")) { Remove-Item "HKCU:\Software\Xkt\Test" -Force }
  if (Test-Path $work) { Remove-Item -LiteralPath $work -Recurse -Force }
}

if ($failures) { Write-Host "$failures check(s) failed"; exit 1 }
Write-Host "all checks passed"
exit 0
