# K-Tech_addons update helper:  guncelle.ps1 -Stage <folder> -Server <url> -Version <v>
# The add-in starts it from the staged package (%LOCALAPPDATA%\K-Tech_addons-update\<v>\) after the user pressed Güncelle.
# It waits until Excel has closed (no EXCEL process; checked every 2 s, gives up after 12 hours), then asks
# "K-Tech_addons <v> kurulsun mu?".  Yes: runs the staged kur.bat with the server address, shows its result and the log
# path, and deletes the stage when the install succeeded (a failed install keeps it).  No: deletes the stage.
# Only one helper runs at a time (mutex Local\K-Tech_addons-update): a second one exits at once.
# The log is guncelle.log beside the stage folder.  Exit codes: 0 done or declined (or another helper waits),
# 1 install failed, 2 Excel did not close in time.
# For tests: XKT_EXCEL_RUNNING=1 / 0 (Excel counts as open / closed), XKT_UPDATE_POLL_MS, XKT_UPDATE_MAX_MS,
# XKT_UPDATE_ANSWER=yes / no (replaces the question; the results are then printed instead of shown),
# XKT_UPDATE_MUTEX (another mutex name); XKT_DRYRUN=1 and kur.bat's other switches reach kur.bat unchanged.
param([string]$Stage, [string]$Server, [string]$Version)
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$title = "K-Tech_addons"
$answer = $env:XKT_UPDATE_ANSWER
$root = if ($Stage) { Split-Path -Parent $Stage } else { $null }
$log = if ($root) { Join-Path $root "guncelle.log" } else { $null }

function Write-Log([string]$text) {
  Write-Host $text
  if (-not $log) { return }
  try {
    if ((Test-Path -LiteralPath $log) -and (Get-Item -LiteralPath $log).Length -gt 1MB) { Remove-Item -LiteralPath $log -Force }
    Add-Content -LiteralPath $log -Value ((Get-Date -Format "yyyy-MM-dd HH:mm:ss ") + $text) -Encoding UTF8
  } catch { }   # the log must never stop the update
}

# A message for the user: a dialog, or printed when the test answer replaces the dialogs.
function Show-Message([string]$text, [string]$icon) {
  Write-Log $text
  if ($answer) { return }
  Show-Box $text "OK" $icon | Out-Null
}

function Show-Box([string]$text, [string]$buttons, [string]$icon) {
  Add-Type -AssemblyName System.Windows.Forms
  # An invisible top-most owner keeps the dialog above Excel's last windows and other programs.
  $owner = New-Object System.Windows.Forms.Form
  $owner.TopMost = $true
  $owner.ShowInTaskbar = $false
  try {
    return [System.Windows.Forms.MessageBox]::Show($owner, $text, $title,
      [System.Windows.Forms.MessageBoxButtons]$buttons, [System.Windows.Forms.MessageBoxIcon]$icon)
  } finally {
    $owner.Dispose()
  }
}

function Remove-Stage() {
  try {
    if (Test-Path -LiteralPath $Stage) { Remove-Item -LiteralPath $Stage -Recurse -Force }
  } catch {
    Write-Log ("Geçici klasör silinemedi: " + $_.Exception.Message)
  }
}

function Test-Excel() {
  if ($env:XKT_EXCEL_RUNNING -eq "1") { return $true }
  if ($env:XKT_EXCEL_RUNNING -eq "0") { return $false }
  return [bool](Get-Process -Name EXCEL -ErrorAction SilentlyContinue)
}

function Get-Number([string]$text, [long]$default) {
  $n = 0L
  if ([long]::TryParse($text, [ref]$n) -and $n -gt 0) { return $n }
  return $default
}

# Runs the staged kur.bat with the server address; returns its exit code, its output goes to the log.
function Invoke-Kur() {
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = Join-Path $env:SystemRoot "System32\cmd.exe"
  $psi.Arguments = "/d /c `"`"$(Join-Path $Stage "kur.bat")`" `"$Server`"`""
  $psi.WorkingDirectory = $root
  $psi.UseShellExecute = $false
  $psi.CreateNoWindow = $true
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true
  $psi.RedirectStandardInput = $true            # kur.bat never waits for a key here
  $psi.StandardOutputEncoding = [Text.Encoding]::UTF8   # kur.bat switches the console to UTF-8 (chcp 65001)
  $psi.StandardErrorEncoding = [Text.Encoding]::UTF8
  $p = [Diagnostics.Process]::Start($psi)
  $p.StandardInput.Close()
  $err = $p.StandardError.ReadToEndAsync()
  $out = $p.StandardOutput.ReadToEnd()
  $p.WaitForExit()
  $script:kurOutput = @(($out + $err.Result) -split "`r?`n" | ForEach-Object { $_.TrimEnd() } | Where-Object { $_ })
  foreach ($line in $script:kurOutput) { Write-Log $line }
  return $p.ExitCode
}

# ---- Arguments: the add-in passes a stage with kur.bat, an http(s) address and a dotted version
if (-not $Stage -or -not (Test-Path -LiteralPath (Join-Path $Stage "kur.bat"))) {
  Write-Host "HATA: Güncelleme klasörü bulunamadı: $Stage"
  exit 1
}
if ($Server -notmatch '^https?://[^\s"%]+$' -or $Version -notmatch '^\d+(\.\d+){1,3}$') {
  Write-Log "HATA: Geçersiz sunucu adresi ya da sürüm: $Server $Version"
  exit 1
}

# ---- One helper at a time
$mutexName = if ($env:XKT_UPDATE_MUTEX) { $env:XKT_UPDATE_MUTEX } else { "Local\K-Tech_addons-update" }
$mutex = New-Object System.Threading.Mutex($false, $mutexName)
$owned = $false
try {
  $owned = $mutex.WaitOne(0)
} catch {
  # the previous helper ended without releasing it: the mutex is ours now
  $e = $_.Exception
  if ($e -is [System.Threading.AbandonedMutexException] -or $e.InnerException -is [System.Threading.AbandonedMutexException]) { $owned = $true }
  else { throw }
}
if (-not $owned) {
  Write-Host "Güncelleme zaten bekliyor: başka bir yardımcı Excel'in kapanmasını bekliyor."
  $mutex.Dispose()
  exit 0
}

$rc = 0
try {
  Set-Location -LiteralPath $root               # the stage must not be the working folder: it is deleted below
  [Environment]::CurrentDirectory = $root
  Write-Log "K-Tech_addons $Version hazır ($Stage, sunucu $Server): Excel'in kapanması bekleniyor."

  # ---- Wait until Excel has closed
  $poll = Get-Number $env:XKT_UPDATE_POLL_MS 2000
  $max = Get-Number $env:XKT_UPDATE_MAX_MS (12L * 3600 * 1000)
  $watch = [Diagnostics.Stopwatch]::StartNew()
  $timedOut = $false
  while (Test-Excel) {
    if ($watch.ElapsedMilliseconds -ge $max) { $timedOut = $true; break }
    Start-Sleep -Milliseconds $poll
  }
  if ($timedOut) {
    Write-Log "Excel kapanmadı; güncelleme bırakıldı. Model görüntüleyicideki Güncelle düğmesiyle yeniden deneyin."
    Remove-Stage
    $rc = 2
  } else {
    # ---- Ask
    $question = "K-Tech_addons $Version kurulsun mu?"
    if ($answer) {
      $yes = $answer -eq "yes"
      Write-Log ("$question " + $(if ($yes) { "Evet (XKT_UPDATE_ANSWER)" } else { "Hayır (XKT_UPDATE_ANSWER)" }))
    } else {
      $yes = (Show-Box $question "YesNo" "Question") -eq [System.Windows.Forms.DialogResult]::Yes
      Write-Log ("$question " + $(if ($yes) { "Evet" } else { "Hayır" }))
    }
    if (-not $yes) {
      Remove-Stage
      Write-Log "Kurulum yapılmadı; görüntüleyici güncellemeyi bir dahaki sefere yeniden önerir."
    } else {
      # ---- Install
      $code = Invoke-Kur
      if ($code -eq 0) {
        Remove-Stage
        Show-Message "K-Tech_addons $Version kuruldu. Excel'i açabilirsiniz.`n`nGünlük: $log" "Information"
      } else {
        $errors = @($script:kurOutput | Where-Object { $_ -match '^(HATA|UYARI):' })
        if (-not $errors.Count) { $errors = @($script:kurOutput | Select-Object -Last 5) }
        Show-Message ("K-Tech_addons $Version kurulamadı (kur.bat çıkış kodu $code).`n`n" + ($errors -join "`n") + "`n`nGünlük: $log") "Error"
        $rc = 1
      }
    }
  }
} catch {
  Write-Log ("HATA: " + $_.Exception.Message)
  try { Show-Message ("K-Tech_addons güncellemesi yapılamadı: " + $_.Exception.Message + "`n`nGünlük: $log") "Error" } catch { }
  $rc = 1
} finally {
  $mutex.ReleaseMutex()
  $mutex.Dispose()
}
exit $rc
