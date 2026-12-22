@echo off
setlocal
rem ============================================================
rem  Slate Word helper: adds "Send to > Slate".
rem  Right-click Word files > Send to > Slate: Word makes a PDF next to
rem  each one and Slate opens it, asking where to put the booklet.
rem  Installs for this user only. Run this file again to remove it.
rem ============================================================
set "DEST=%APPDATA%\Slate"
set "SENDTO=%APPDATA%\Microsoft\Windows\SendTo\Slate.lnk"
set "OLDSENDTO=%APPDATA%\Microsoft\Windows\SendTo\Slate booklet (PDF).lnk"
set "SELF=%~f0"
title Slate Word helper
echo.
echo   Slate Word helper
echo   -----------------
if exist "%SENDTO%" goto :already
:install
del "%OLDSENDTO%" >nul 2>&1
if not exist "%DEST%" mkdir "%DEST%"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$t = Get-Content -LiteralPath $env:SELF -Raw; $i = $t.IndexOf('#' + '#SLATE-SCRIPT#' + '#'); [IO.File]::WriteAllText((Join-Path $env:DEST 'SlateWordToPdf.ps1'), $t.Substring($i), (New-Object Text.UTF8Encoding $true))"
if errorlevel 1 goto :failed
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s = (New-Object -ComObject WScript.Shell).CreateShortcut($env:SENDTO); $s.TargetPath = (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'); $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -File ' + [char]34 + (Join-Path $env:DEST 'SlateWordToPdf.ps1') + [char]34; $s.IconLocation = (Join-Path $env:WINDIR 'System32\imageres.dll') + ',-102'; $s.Description = 'Put Word files into Slate as booklets'; $s.Save()"
if errorlevel 1 goto :failed
echo.
echo   Installed.
echo.
echo   To use it: right-click a Word file (or several) in File Explorer,
echo   then Send to ^> Slate.
echo   On Windows 11, Send to is under "Show more options"
echo   (or hold Shift while you right-click).
echo.
echo   Word makes a PDF next to the Word file, and Slate opens and asks
echo   which page to put the booklet on. (Slate needs to be installed
echo   as an app: in Chrome, the Install button in Slate's top bar.)
echo.
echo   To remove the helper, run this file again.
echo.
pause
exit /b 0
:already
echo.
echo   The helper is already installed.
echo.
choice /c RUC /n /m "  [R] Reinstall   [U] Uninstall   [C] Cancel : "
if errorlevel 3 exit /b 0
if errorlevel 2 goto :uninstall
goto :install
:uninstall
del "%SENDTO%" >nul 2>&1
del "%OLDSENDTO%" >nul 2>&1
del "%DEST%\SlateWordToPdf.ps1" >nul 2>&1
rmdir "%DEST%" >nul 2>&1
echo.
echo   Removed. Your Word files and PDFs are untouched.
echo.
pause
exit /b 0
:failed
echo.
echo   Sorry, the helper couldn't be installed on this computer.
echo   (Some school computers don't allow scripts.)
echo   You can still save a PDF from Word: File ^> Save a Copy ^> PDF.
echo.
pause
exit /b 1

##SLATE-SCRIPT##
# Slate Word helper: makes a PDF next to each Word file it is given, using Word itself,
# so the PDF looks exactly like the document. The Word files are only read, never changed.
$ErrorActionPreference = 'Stop'
$Host.UI.RawUI.WindowTitle = 'Send to Slate'
$wordTypes = @('.doc', '.docx', '.docm', '.dot', '.dotx', '.rtf', '.odt')
$files = @()
$skipped = @()
foreach ($a in $args) {
  if (Test-Path -LiteralPath $a -PathType Container) { $skipped += "$a (a folder: choose the Word files inside it instead)"; continue }
  if ($wordTypes -contains [IO.Path]::GetExtension($a).ToLower()) { $files += $a }
  elseif (Test-Path -LiteralPath $a) { $skipped += "$([IO.Path]::GetFileName($a)) (not a Word file)" }
}
Write-Host ''
Write-Host '  Send to Slate' -ForegroundColor Cyan
Write-Host ''
if ($files.Count -eq 0) {
  Write-Host '  No Word files were chosen.'
  foreach ($s in $skipped) { Write-Host "  Skipped: $s" }
  Write-Host ''; Read-Host '  Press Enter to close' | Out-Null; exit
}
function Get-FreeName([string]$base) {
  $p = "$base.pdf"; $n = 2
  while (Test-Path -LiteralPath $p) { $p = "$base ($n).pdf"; $n++ }
  return $p
}
$word = $null; $made = @(); $madePaths = @(); $failed = @()
try {
  try { $word = New-Object -ComObject Word.Application }
  catch {
    Write-Host '  Microsoft Word could not be started. Is Word installed on this computer?' -ForegroundColor Red
    Write-Host ''; Read-Host '  Press Enter to close' | Out-Null; exit
  }
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $i = 0
  foreach ($f in $files) {
    $i++
    $name = [IO.Path]::GetFileName($f)
    Write-Host "  Converting $i of $($files.Count): $name"
    $doc = $null
    try {
      $full = (Resolve-Path -LiteralPath $f).ProviderPath
      $out = Get-FreeName (Join-Path ([IO.Path]::GetDirectoryName($full)) ([IO.Path]::GetFileNameWithoutExtension($full)))
      # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument)
      $doc = $word.Documents.Open($full, $false, $true, $false, 'slate-no-password')
      $doc.ExportAsFixedFormat($out, 17)   # 17 = PDF
      $made += [IO.Path]::GetFileName($out); $madePaths += $out
    } catch {
      $failed += "$name (it may be password-protected, open elsewhere, or still downloading)"
    } finally {
      if ($doc) { try { $doc.Close(0) } catch {} ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
    }
  }
} finally {
  if ($word) { try { $word.Quit(0) } catch {} ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
# Find the installed Slate app (Chrome or Edge put a shortcut in the Start menu) so the PDFs can be opened in it.
function Find-Slate {
  $places = @("$env:APPDATA\Microsoft\Windows\Start Menu\Programs", [Environment]::GetFolderPath('Desktop'))
  $sh = New-Object -ComObject WScript.Shell
  foreach ($pl in $places) {
    if (-not (Test-Path -LiteralPath $pl)) { continue }
    foreach ($l in (Get-ChildItem -LiteralPath $pl -Recurse -Filter 'Slate.lnk' -ErrorAction SilentlyContinue)) {
      $k = $sh.CreateShortcut($l.FullName)
      if ($k.Arguments -match '--app-id=') { return $k }
    }
  }
  return $null
}
$opened = $false
if ($madePaths.Count) {
  $app = Find-Slate
  if ($app) {
    Write-Host ''
    Write-Host '  Opening in Slate...'
    foreach ($pdf in $madePaths) {
      Start-Process -FilePath $app.TargetPath -ArgumentList ($app.Arguments + ' ' + [char]34 + $pdf + [char]34)
      Start-Sleep -Milliseconds 1500
    }
    $opened = $true
  }
}
Write-Host ''
if ($made.Count) {
  Write-Host "  Done: made $($made.Count) PDF$(if ($made.Count -ne 1) {'s'}) next to the Word file$(if ($made.Count -ne 1) {'s'})." -ForegroundColor Green
  foreach ($m in $made) { Write-Host "    $m" }
}
foreach ($s in $skipped) { Write-Host "  Skipped: $s" -ForegroundColor Yellow }
foreach ($x in $failed) { Write-Host "  Couldn't convert: $x" -ForegroundColor Red }
if ($made.Count -and -not $opened) {
  Write-Host ''
  Write-Host "  Couldn't find Slate installed as an app on this computer, so the PDF wasn't opened." -ForegroundColor Yellow
  Write-Host '  Install it from Chrome (the Install button in Slate), or right-click the PDF > Open with > Slate.'
  Start-Process explorer.exe -ArgumentList ('/select,' + [char]34 + $madePaths[0] + [char]34)
}
Write-Host ''
if ($failed.Count -or $skipped.Count -or ($made.Count -and -not $opened)) { Read-Host '  Press Enter to close' | Out-Null }
else { Write-Host '  This window closes by itself.'; Start-Sleep -Seconds 3 }
