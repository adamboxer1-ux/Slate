@echo off
rem ============================================================
rem  Slate helper. Puts Word files and PowerPoint decks straight into Slate:
rem    right-click a Word file or deck > Open with > Slate
rem    or select several > Send to > Slate
rem  Word or PowerPoint makes a PDF next to each file and Slate opens it.
rem  For this user only. Run this file again to remove it.
rem ============================================================
set "SLATEDIR=%APPDATA%\Slate"
set "SELF=%~f0"
if not exist "%SLATEDIR%" mkdir "%SLATEDIR%"
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command "$t = Get-Content -LiteralPath $env:SELF -Raw; $i = $t.IndexOf('#' + '#SLATE-SCRIPT#' + '#'); [IO.File]::WriteAllText((Join-Path $env:SLATEDIR 'SlateWordToPdf.ps1'), $t.Substring($i), (New-Object Text.UTF8Encoding $true))"
if errorlevel 1 goto :failed
start "" powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%SLATEDIR%\SlateWordToPdf.ps1" -Setup
exit /b 0
:failed
echo.
echo   Sorry, the Slate Word helper couldn't be set up on this computer.
echo   (Some school computers don't allow scripts.)
echo   You can still save a PDF from Word: File ^> Save a Copy ^> PDF.
echo.
pause
exit /b 1

##SLATE-SCRIPT##
# Slate Word helper. Makes a PDF next to each Word file it's given (using Word itself, so it looks exactly
# like the document; the Word file is only read) and opens it in Slate, which asks where to put the booklet.
# Run with -Setup to install or remove the "Open with > Slate" and "Send to > Slate" menu items.
param([switch]$Setup, [switch]$SelfUpdate, [switch]$RefreshMenus, [Parameter(ValueFromRemainingArguments = $true)][string[]]$Paths)
$HelperVersion = 3      # bump this, and helper/version.txt on the site, whenever the helper changes
$Site = 'https://adamboxer1-ux.github.io/Slate/helper/'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$Me      = $MyInvocation.MyCommand.Path
$PS      = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$SendTo  = Join-Path $env:APPDATA 'Microsoft\Windows\SendTo\Slate.lnk'
$OldSend = Join-Path $env:APPDATA 'Microsoft\Windows\SendTo\Slate booklet (PDF).lnk'
$ProgId  = 'Slate.WordBooklet'
$Classes = 'HKCU:\Software\Classes'
$WordExt = @('.doc', '.docx', '.docm', '.dot', '.dotx', '.rtf', '.odt')
$PptExt  = @('.ppt', '.pptx', '.pptm', '.pps', '.ppsx', '.odp')
$AllExt  = $WordExt + $PptExt
$Accent  = [Drawing.Color]::FromArgb(37, 99, 235)
$Font    = New-Object Drawing.Font('Segoe UI', 10)
$Bold    = New-Object Drawing.Font('Segoe UI Semibold', 13)

function New-Window([string]$title, [int]$w, [int]$h) {
  $f = New-Object Windows.Forms.Form
  $f.Text = $title; $f.ClientSize = New-Object Drawing.Size($w, $h)
  $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'
  $f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.BackColor = [Drawing.Color]::White
  $f.Font = $Font; $f.TopMost = $true; $f.ShowIcon = $false
  return $f
}
function Add-Label($form, [string]$text, [int]$x, [int]$y, [int]$w, [int]$h, $font) {
  $l = New-Object Windows.Forms.Label
  $l.Text = $text; $l.Location = New-Object Drawing.Point($x, $y); $l.Size = New-Object Drawing.Size($w, $h)
  if ($font) { $l.Font = $font }
  $form.Controls.Add($l); return $l
}
function Add-Button($form, [string]$text, [int]$x, [int]$y, [bool]$primary) {
  $b = New-Object Windows.Forms.Button
  $b.Text = $text; $b.Location = New-Object Drawing.Point($x, $y); $b.Size = New-Object Drawing.Size(120, 34)
  $b.FlatStyle = 'Flat'
  if ($primary) { $b.BackColor = $Accent; $b.ForeColor = [Drawing.Color]::White; $b.FlatAppearance.BorderSize = 0 }
  else { $b.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(209, 213, 219) }
  $form.Controls.Add($b); return $b
}
function Show-Message([string]$title, [string]$text) {
  $f = New-Window $title 460 230
  Add-Label $f $title 24 18 410 30 $Bold | Out-Null
  Add-Label $f $text 24 56 410 120 $null | Out-Null
  $ok = Add-Button $f 'OK' 316 180 $true; $ok.Add_Click({ $f.Close() }); $f.AcceptButton = $ok
  [void]$f.ShowDialog()
}

# ---------------- install / remove ----------------
function Test-Installed { return (Test-Path -LiteralPath $SendTo) -or (Test-Path "$Classes\$ProgId") }
# Create a registry key, one level at a time, never touching keys that already exist (so Word's own
# file associations are left exactly as they are).
function Ensure-Key([string]$path) {
  if (Test-Path -LiteralPath $path) { return }
  $parent = Split-Path -Path $path -Parent
  if ($parent -and -not (Test-Path -LiteralPath $parent)) { Ensure-Key $parent }
  New-Item -Path $path | Out-Null
}
function Install-Helper {
  Remove-Item -LiteralPath $OldSend -ErrorAction SilentlyContinue
  $cmdLine = '"' + $PS + '" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $Me + '" "%1"'
  Ensure-Key "$Classes\$ProgId\shell\open\command"
  Set-Item -Path "$Classes\$ProgId" -Value 'Slate booklet'
  New-ItemProperty -Path "$Classes\$ProgId\shell\open" -Name 'FriendlyAppName' -Value 'Slate' -Force | Out-Null
  Set-Item -Path "$Classes\$ProgId\shell\open\command" -Value $cmdLine
  Ensure-Key "$Classes\$ProgId\Application"
  New-ItemProperty -Path "$Classes\$ProgId\Application" -Name 'ApplicationName' -Value 'Slate' -Force | Out-Null
  New-ItemProperty -Path "$Classes\$ProgId\Application" -Name 'ApplicationDescription' -Value 'Put this Word file into Slate as a booklet' -Force | Out-Null
  Ensure-Key "$Classes\$ProgId\DefaultIcon"
  Set-Item -Path "$Classes\$ProgId\DefaultIcon" -Value ((Join-Path $env:WINDIR 'System32\imageres.dll') + ',-102')
  foreach ($e in $AllExt) {
    Ensure-Key "$Classes\$e\OpenWithProgids"
    New-ItemProperty -Path "$Classes\$e\OpenWithProgids" -Name $ProgId -Value '' -PropertyType String -Force | Out-Null
  }
  $s = (New-Object -ComObject WScript.Shell).CreateShortcut($SendTo)
  $s.TargetPath = $PS
  $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $Me + '"'
  $s.IconLocation = (Join-Path $env:WINDIR 'System32\imageres.dll') + ',-102'
  $s.Description = 'Put Word files and PowerPoint decks into Slate'
  $s.Save()
}
function Uninstall-Helper {
  Remove-Item -LiteralPath $SendTo, $OldSend -ErrorAction SilentlyContinue
  foreach ($e in $AllExt) { Remove-ItemProperty -Path "$Classes\$e\OpenWithProgids" -Name $ProgId -ErrorAction SilentlyContinue }
  Remove-Item -Path "$Classes\$ProgId" -Recurse -ErrorAction SilentlyContinue
}
# ---------------- keeping itself up to date ----------------
# After it has been used, the helper checks Slate's own site (at most once a day, in the background) and,
# if there's a newer version, replaces itself and refreshes its menu items. Nothing happens if offline.
if ($RefreshMenus) { if (Test-Installed) { try { Install-Helper } catch {} }; exit }
if ($SelfUpdate) {
  try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $wc = New-Object Net.WebClient
    $latest = [int](($wc.DownloadString($Site + 'version.txt')).Trim())
    if ($latest -gt $HelperVersion) {
      $text = $wc.DownloadString($Site + 'Install-Slate-Word-helper.cmd')
      $mark = '#' + '#SLATE-SCRIPT#' + '#'
      $i = $text.IndexOf($mark)
      if ($i -ge 0 -and $text.Contains('function Install-Helper')) {
        [IO.File]::WriteAllText($Me, $text.Substring($i), (New-Object Text.UTF8Encoding $true))
        Start-Process -FilePath $PS -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $Me + '" -RefreshMenus')
      }
    }
  } catch {}
  exit
}
function Start-UpdateCheck {
  try {
    $stamp = Join-Path (Split-Path $Me) 'last-update-check.txt'
    if ((Test-Path -LiteralPath $stamp) -and ((Get-Date) - (Get-Item -LiteralPath $stamp).LastWriteTime).TotalHours -lt 20) { return }
    Set-Content -LiteralPath $stamp -Value (Get-Date -Format o)
    Start-Process -FilePath $PS -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $Me + '" -SelfUpdate')
  } catch {}
}

if ($Setup) {
  $installed = Test-Installed
  $f = New-Window 'Slate helper' 520 300
  Add-Label $f 'Slate helper: Word and PowerPoint' 24 18 470 30 $Bold | Out-Null
  $body = Add-Label $f '' 24 58 470 170 $null
  if ($installed) {
    $body.Text = "The helper is already installed.`n`nReinstall it to update it, or uninstall it to remove the Slate items from your right-click menu. Your Word files and PDFs are never touched."
    $b1 = Add-Button $f 'Reinstall' 380 246 $true; $b2 = Add-Button $f 'Uninstall' 250 246 $false; $b3 = Add-Button $f 'Close' 120 246 $false
  } else {
    $body.Text = "Puts Word files and PowerPoint decks straight into Slate.`n`nAfter installing, right-click one and choose Open with > Slate. For several at once, select them and choose Send to > Slate.`n`nWord or PowerPoint makes a PDF next to each file, then Slate opens and asks which page to put it on. It's for you only, and nothing else on this computer changes."
    $b1 = Add-Button $f 'Install' 380 246 $true; $b3 = Add-Button $f 'Cancel' 250 246 $false; $b2 = $null
  }
  $script:choice = ''
  $b1.Add_Click({ $script:choice = 'install'; $f.Close() })
  if ($b2) { $b2.Add_Click({ $script:choice = 'uninstall'; $f.Close() }) }
  $b3.Add_Click({ $f.Close() })
  $f.AcceptButton = $b1
  [void]$f.ShowDialog()
  try {
    if ($script:choice -eq 'install') {
      Install-Helper
      Show-Message 'Installed' "Right-click a Word file or PowerPoint deck > Open with > Slate.`nFor several files: select them > Send to > Slate.`n`nSlate needs to be installed as an app (the Install button in Slate's top bar).`n`nThe helper keeps itself up to date."
    } elseif ($script:choice -eq 'uninstall') {
      Uninstall-Helper
      Show-Message 'Removed' 'The Slate items are gone from your right-click menu. Your Word files and PDFs are untouched.'
    }
  } catch {
    Show-Message "Couldn't finish" ("Something went wrong: " + $_.Exception.Message + "`n`nYou can still save a PDF from Word: File > Save a Copy > PDF.")
  }
  exit
}

# ---------------- converting ----------------
$files = @(); $skipped = @()
foreach ($a in $Paths) {
  if (-not $a) { continue }
  if (Test-Path -LiteralPath $a -PathType Container) { $skipped += "$([IO.Path]::GetFileName($a)) (a folder)"; continue }
  if ($AllExt -contains [IO.Path]::GetExtension($a).ToLower()) { $files += $a }
  elseif (Test-Path -LiteralPath $a) { $skipped += "$([IO.Path]::GetFileName($a)) (not a Word or PowerPoint file)" }
}
if ($files.Count -eq 0) { Show-Message 'Send to Slate' ("No Word or PowerPoint files were chosen.`n" + ($skipped -join "`n")); exit }

function Get-FreeName([string]$base) {
  $p = "$base.pdf"; $n = 2
  while (Test-Path -LiteralPath $p) { $p = "$base ($n).pdf"; $n++ }
  return $p
}
function Find-Slate {
  $places = @((Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs'), [Environment]::GetFolderPath('Desktop'))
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

$win = New-Window 'Send to Slate' 460 150
$title = Add-Label $win 'Sending to Slate' 24 16 410 28 $Bold
$status = Add-Label $win 'Starting Word...' 24 50 410 24 $null
$bar = New-Object Windows.Forms.ProgressBar
$bar.Location = New-Object Drawing.Point(24, 86); $bar.Size = New-Object Drawing.Size(410, 18)
$bar.Maximum = $files.Count * 2 + 1; $win.Controls.Add($bar)
$script:made = @(); $script:failed = @()
$win.Add_Shown({
  $word = $null; $pp = $null; $ppWasOpen = $false
  try {
    $i = 0
    foreach ($f in $files) {
      $i++; $name = [IO.Path]::GetFileName($f)
      $status.Text = "Making a PDF of $name" + $(if ($files.Count -gt 1) { "  ($i of $($files.Count))" } else { '' })
      $bar.Value = [Math]::Min($bar.Maximum, $i * 2 - 1); [Windows.Forms.Application]::DoEvents()
      $doc = $null; $isPpt = $PptExt -contains [IO.Path]::GetExtension($f).ToLower()
      try {
        $full = (Resolve-Path -LiteralPath $f).ProviderPath
        $out = Get-FreeName (Join-Path ([IO.Path]::GetDirectoryName($full)) ([IO.Path]::GetFileNameWithoutExtension($full)))
        if ($isPpt) {
          if (-not $pp) {
            try { $pp = New-Object -ComObject PowerPoint.Application }
            catch { $script:failed += "$name (PowerPoint could not be started. Is it installed on this computer?)"; continue }
            $ppWasOpen = $pp.Presentations.Count -gt 0     # PowerPoint was already open: leave it open afterwards
          }
          # Open(FileName, ReadOnly, Untitled, WithWindow): read-only, without showing a window
          $doc = $pp.Presentations.Open($full, -1, 0, 0)
          $doc.SaveAs($out, 32)                             # 32 = PDF
        } else {
          if (-not $word) {
            try { $word = New-Object -ComObject Word.Application }
            catch { $script:failed += "$name (Word could not be started. Is it installed on this computer?)"; continue }
            $word.Visible = $false; $word.DisplayAlerts = 0
          }
          $doc = $word.Documents.Open($full, $false, $true, $false, 'slate-no-password')
          $doc.ExportAsFixedFormat($out, 17)                # 17 = PDF
        }
        $script:made += $out
      } catch { $script:failed += "$name (it may be password-protected, open elsewhere, or still downloading)" }
      finally { if ($doc) { try { if ($isPpt) { $doc.Close() } else { $doc.Close(0) } } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } }
      $bar.Value = [Math]::Min($bar.Maximum, $i * 2); [Windows.Forms.Application]::DoEvents()
    }
  } finally {
    if ($word) { try { $word.Quit(0) } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    if ($pp) { try { if (-not $ppWasOpen -and $pp.Presentations.Count -eq 0) { $pp.Quit() } } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pp) }
  }
  if ($script:made.Count) {
    $app = Find-Slate
    if ($app) {
      $status.Text = 'Opening in Slate...'; $bar.Value = $bar.Maximum; [Windows.Forms.Application]::DoEvents()
      foreach ($pdf in $script:made) {
        Start-Process -FilePath $app.TargetPath -ArgumentList ($app.Arguments + ' ' + [char]34 + $pdf + [char]34)
        Start-Sleep -Milliseconds 1500
      }
      $script:opened = $true
    }
  }
  $win.Close()
})
[void]$win.ShowDialog()
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
Start-UpdateCheck

$notes = @()
if ($script:made.Count -and -not $script:opened) {
  $notes += "Couldn't find Slate installed as an app, so the PDF wasn't opened. Install Slate from Chrome (the Install button in its top bar), or right-click the PDF > Open with > Slate."
  Start-Process explorer.exe -ArgumentList ('/select,' + [char]34 + $script:made[0] + [char]34)
}
foreach ($x in $script:failed) { $notes += "Couldn't convert: $x" }
foreach ($s in $skipped) { $notes += "Skipped: $s" }
if ($notes.Count) { Show-Message 'Send to Slate' ($notes -join "`n`n") }
