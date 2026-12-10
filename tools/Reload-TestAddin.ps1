# Test helper: unload the add-in from the test Excel instance, rebuild it,
# and load the new build. The test instance is found through a saved workbook
# it has open: pass that workbook's path as -Anchor.
param([Parameter(Mandatory)][string]$Anchor)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Win32Tools.ps1')
$root = Split-Path $PSScriptRoot
$xl = Get-OTExcel ([IO.Path]::GetFullPath($Anchor))
# Add-ins are not listed when enumerating Workbooks, but Item() finds them.
try { $xl.Workbooks.Item('WorkbookTabs.xlam').Close($false) } catch {}
& (Join-Path $root 'build.ps1') | Select-Object -Last 1
$null = $xl.Workbooks.Open((Join-Path $root 'dist\WorkbookTabs.xlam'))
Start-Sleep -Milliseconds 1200
$xl.Run("'WorkbookTabs.xlam'!OT_DebugState")
