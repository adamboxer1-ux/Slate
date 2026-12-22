@echo off
setlocal
rem ============================================================
rem  Slate Word helper: adds "Send to > Slate booklet (PDF)".
rem  Right-click Word files > Send to > Slate booklet (PDF)
rem  and Word makes a PDF next to each one. Nothing else changes.
rem  Installs for this user only. Run this file again to remove it.
rem ============================================================
set "DEST=%APPDATA%\Slate"
set "SENDTO=%APPDATA%\Microsoft\Windows\SendTo\Slate booklet (PDF).lnk"
set "SELF=%~f0"
title Slate Word helper
echo.
echo   Slate Word helper
echo   -----------------
if exist "%SENDTO%" goto :already
:install
if not exist "%DEST%" mkdir "%DEST%"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$t = Get-Content -LiteralPath $env:SELF -Raw; $i = $t.IndexOf('#' + '#SLATE-SCRIPT#' + '#'); [IO.File]::WriteAllText((Join-Path $env:DEST 'SlateWordToPdf.ps1'), $t.Substring($i), (New-Object Text.UTF8Encoding $true))"
if errorlevel 1 goto :failed
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s = (New-Object -ComObject WScript.Shell).CreateShortcut($env:SENDTO); $s.TargetPath = (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'); $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -File ' + [char]34 + (Join-Path $env:DEST 'SlateWordToPdf.ps1') + [char]34; $s.IconLocation = (Join-Path $env:WINDIR 'System32\imageres.dll') + ',-102'; $s.Description = 'Make a PDF of Word files for Slate booklets'; $s.Save()"
if errorlevel 1 goto :failed
echo.
echo   Installed.
echo.
echo   To use it: right-click a Word file (or several) in File Explorer,
echo   then Send to ^> Slate booklet (PDF).
echo   On Windows 11, Send to is under "Show more options"
echo   (or hold Shift while you right-click).
echo.
echo   The PDF appears next to the Word file. Then drag it into Slate,
echo   or right-click it ^> Open with ^> Slate.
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
$Host.UI.RawUI.WindowTitle = 'Slate booklet (PDF)'
$wordTypes = @('.doc', '.docx', '.docm', '.dot', '.dotx', '.rtf', '.odt')
$files = @()
$skipped = @()
foreach ($a in $args) {
  if (Test-Path -LiteralPath $a -PathType Container) { $skipped += "$a (a folder: choose the Word files inside it instead)"; continue }
  if ($wordTypes -contains [IO.Path]::GetExtension($a).ToLower()) { $files += $a }
  elseif (Test-Path -LiteralPath $a) { $skipped += "$([IO.Path]::GetFileName($a)) (not a Word file)" }
}
Write-Host ''
Write-Host '  Slate booklet (PDF)' -ForegroundColor Cyan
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
$word = $null; $made = @(); $failed = @()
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
      $made += [IO.Path]::GetFileName($out)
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
Write-Host ''
if ($made.Count) {
  Write-Host "  Done: made $($made.Count) PDF$(if ($made.Count -ne 1) {'s'}) next to the Word file$(if ($made.Count -ne 1) {'s'})." -ForegroundColor Green
  foreach ($m in $made) { Write-Host "    $m" }
}
foreach ($s in $skipped) { Write-Host "  Skipped: $s" -ForegroundColor Yellow }
foreach ($x in $failed) { Write-Host "  Couldn't convert: $x" -ForegroundColor Red }
Write-Host ''
if ($failed.Count -or $skipped.Count) { Read-Host '  Press Enter to close' | Out-Null }
else { Write-Host '  This window closes by itself.'; Start-Sleep -Seconds 3 }
