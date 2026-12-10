# Test helper: checks that Excel can always close with the add-in loaded, and
# that the add-in comes back when a quit is cancelled at "Save changes?".
# Each run starts its own visible Excel (never touches other instances), loads
# the add-in (dist\WorkbookTabs.xlam unless -AddIn says otherwise) with
# Workbooks.Open, runs one scenario and quits.
# Scenarios: closeall-then-quit, quit-with-books, titlebar-close-last,
#   titlebar-last-dirty-cancel, quit-all-dirty-cancel, unload-addin, uninstall-path
param([string]$Scenario, [string]$AddIn = (Join-Path (Split-Path $PSScriptRoot) 'dist\WorkbookTabs.xlam'))
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
. "$root\tools\Win32Tools.ps1"

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $true
$xlPid = [uint32]0
[void][OTWin]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$out = @("scenario $Scenario, pid $xlPid")
$null = $xl.Workbooks.Open($AddIn)
Start-Sleep -Milliseconds 800
$books = @()
for ($i = 0; $i -lt 3; $i++) { $books += $xl.Workbooks.Add(); Start-Sleep -Milliseconds 500 }
$books[1].Worksheets.Item(1).Range('A1').Value2 = 'dirty'
Start-Sleep -Milliseconds 1200
$out += ($xl.Run("'WorkbookTabs.xlam'!OT_DebugState").Split("`n")[0])
$mainHwnd = [IntPtr]$books[0].Windows.Item(1).Hwnd

function Wait-SavePrompt {
  for ($i = 0; $i -lt 20; $i++) {
    Start-Sleep -Milliseconds 250
    foreach ($h in [OTWin]::TopLevel($xlPid)) { if ([OTWin]::Cls($h) -eq 'NUIDialog' -and [OTWin]::IsWindowVisible($h)) { return $h } }
  }
  return [IntPtr]::Zero
}
function Test-AfterCancel {
  $nui = Wait-SavePrompt
  $script:out += "save prompt shown: " + ($nui -ne [IntPtr]::Zero)
  [void][OTWin]::PostMessage($nui, 0x10, [IntPtr]::Zero, [IntPtr]::Zero)   # Cancel
  Start-Sleep -Seconds 2
  $script:out += "dialogs after cancel: " + (([OTWin]::Dialogs($xlPid, $false)) -join ' | ')
  $script:out += "after cancel: " + ($xl.Run("'WorkbookTabs.xlam'!OT_DebugState").Split("`n")[0])
  # Tabs still work after the revival.
  $xl.ActiveSheet.Range('B2').Select()
  $xl.Run("'WorkbookTabs.xlam'!OT_NextTab")
  Start-Sleep -Milliseconds 800
  $script:out += "after next tab: active window '" + $xl.ActiveWindow.Caption + "', " + (($xl.Run("'WorkbookTabs.xlam'!OT_DebugState").Split("`n")[0]) -replace '.*(tabs=\d+; active=\d+).*', '$1')
}

switch ($Scenario) {
  'closeall-then-quit' {
    $xl.DisplayAlerts = $false
    foreach ($b in $books) { $b.Close($false) }
    $xl.Quit()
  }
  'quit-with-books' {
    foreach ($b in $books) { $b.Saved = $true }
    $xl.Quit()
  }
  'titlebar-close-last' {
    $xl.DisplayAlerts = $false
    $books[1].Close($false); $books[2].Close($false)
    Start-Sleep -Milliseconds 800
    $xl.DisplayAlerts = $true
    [void][OTWin]::PostMessage($mainHwnd, 0x112, [IntPtr]0xF060, [IntPtr]::Zero)
  }
  'titlebar-last-dirty-cancel' {
    $xl.DisplayAlerts = $false
    $books[1].Close($false); $books[2].Close($false)
    $xl.DisplayAlerts = $true
    $books[0].Worksheets.Item(1).Range('A1').Value2 = 'dirty'
    Start-Sleep -Milliseconds 800
    [void][OTWin]::PostMessage($mainHwnd, 0x112, [IntPtr]0xF060, [IntPtr]::Zero)
    Test-AfterCancel
    $xl.Workbooks.Add() | Out-Null
    for ($i = 1; $i -le $xl.Workbooks.Count; $i++) { $xl.Workbooks.Item($i).Saved = $true }
    $xl.Quit()
  }
  'quit-all-dirty-cancel' {
    # WM_CLOSE on a workbook window = File > Exit (quit Excel).
    [void][OTWin]::PostMessage($mainHwnd, 0x10, [IntPtr]::Zero, [IntPtr]::Zero)
    Test-AfterCancel
    for ($i = 1; $i -le $xl.Workbooks.Count; $i++) { $xl.Workbooks.Item($i).Saved = $true }
    $xl.Quit()
  }
  'unload-addin' {
    $xl.Workbooks.Item('WorkbookTabs.xlam').Close($false)
    Start-Sleep -Seconds 3
    $h = [IntPtr]$xl.ActiveWindow.Hwnd
    $desk = [OTWin]::Child($h, 'XLDESK')
    $xl.ActiveSheet.Range('C3').Select()     # an event after unload must not revive it
    Start-Sleep -Seconds 1
    $out += "after unload: desk=" + [OTWin]::RectStr($desk, $h) + " addinStillOpen=" + $(try { [bool]$xl.Workbooks.Item('WorkbookTabs.xlam') } catch { $false })
    $out += "dialogs: " + (([OTWin]::Dialogs($xlPid, $false)) -join ' | ')
    foreach ($b in $books) { $b.Saved = $true }
    $xl.Quit()
  }
  'uninstall-path' {
    $null = $xl.Workbooks.Add()          # queues a refresh
    $xl.Run("'WorkbookTabs.xlam'!OT_Uninstall")
    $xl.Workbooks.Item('WorkbookTabs.xlam').Close($false)
    Start-Sleep -Seconds 3
    $out += "after uninstall: dialogs=" + (([OTWin]::Dialogs($xlPid, $false)) -join ' | ') + " addinReopened=" + $(try { [bool]$xl.Workbooks.Item('WorkbookTabs.xlam') } catch { $false })
    for ($i = 1; $i -le $xl.Workbooks.Count; $i++) { $xl.Workbooks.Item($i).Saved = $true }
    $xl.Quit()
  }
}
$books = $null; $b = $null
[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl); $xl = $null
[GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()

$exited = $false
for ($i = 0; $i -lt 30; $i++) {
  Start-Sleep -Milliseconds 500
  if (-not (Get-Process -Id $xlPid -ErrorAction SilentlyContinue)) { $exited = $true; break }
  $d = [OTWin]::Dialogs($xlPid, $false)
  if ($d.Count -gt 0) { $out += "DIALOG: " + ($d -join ' | '); break }
}
$out += "exited=$exited"
if (-not $exited) {
  foreach ($h in [OTWin]::TopLevel($xlPid)) {
    $c = [OTWin]::Cls($h)
    if ($c -in '#32770','XLMAIN','wndclass_desked_gsk','NUIDialog','ThunderDFrame') {
      $out += ("  {0:X} [{1}] '{2}' vis={3}" -f $h.ToInt64(), $c, [OTWin]::Txt($h), [OTWin]::IsWindowVisible($h))
      if ($c -eq '#32770' -and [OTWin]::Txt($h) -eq 'Microsoft Visual Basic') {
        $btn = [OTWin]::FindWindowEx($h, [IntPtr]::Zero, 'Button', '&Debug')
        [void][OTWin]::PostMessage($btn, 0xF5, [IntPtr]::Zero, [IntPtr]::Zero)
        Start-Sleep -Seconds 2
        foreach ($v in [OTWin]::TopLevel($xlPid)) {
          if ([OTWin]::Cls($v) -eq 'wndclass_desked_gsk' -and [OTWin]::IsWindowVisible($v)) {
            [OTWin]::Capture($v, "$env:TEMP\WorkbookTabs_break_$Scenario.png"); $out += "  captured VBE: " + [OTWin]::Txt($v)
          }
        }
      }
    }
  }
  Stop-Process -Id $xlPid -Force; $out += "(killed test instance)"
}
$out
