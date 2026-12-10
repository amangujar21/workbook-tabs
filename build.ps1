<#
.SYNOPSIS
  Builds dist\WorkbookTabs.xlam from the VBA source in src\.

.DESCRIPTION
  Drives a hidden Excel through COM: creates a workbook, imports the modules,
  creates the two UserForms, compiles the project (any compile error is
  reported with its module and line), saves the add-in and finally adds the
  ribbon XML (src\customUI14.xml) to the package.

  Excel must allow programmatic access to VBA projects:
  File > Options > Trust Center > Trust Center Settings > Macro Settings >
  "Trust access to the VBA project object model".
#>
[CmdletBinding()]
param(
    [string]$OutFile,
    [string]$SourceDir,
    [switch]$SkipCompile
)
$ErrorActionPreference = 'Stop'
# Defaults are set here: in Windows PowerShell 5.1, $PSScriptRoot is empty in
# the param() defaults of a [CmdletBinding()] script run with "powershell -File".
if (-not $OutFile) { $OutFile = Join-Path $PSScriptRoot 'dist\WorkbookTabs.xlam' }
if (-not $SourceDir) { $SourceDir = Join-Path $PSScriptRoot 'src' }
$src = $SourceDir
$tmp = Join-Path $PSScriptRoot 'build\tmp'
$tools = Join-Path $PSScriptRoot 'tools\Win32Tools.ps1'
New-Item -ItemType Directory -Force $tmp, (Split-Path $OutFile) | Out-Null
$OutFile = [IO.Path]::GetFullPath($OutFile)

# VBA imports ANSI text with CRLF line ends. Keep the source plain ASCII.
function Get-VbaText([string]$path) {
    $text = [IO.File]::ReadAllText($path)
    if ($text -match '[^\x00-\x7F]') { throw "$path contains non-ASCII characters. Use ChrW() in VBA source instead." }
    return ($text -replace "`r?`n", "`r`n")
}

if (Test-Path $OutFile) { Remove-Item $OutFile -Force }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.EnableEvents = $false
try {
    $wb = $xl.Workbooks.Add()
    $proj = $wb.VBProject
    $proj.Name = 'WorkbookTabs'
    $proj.Description = 'Workbook Tabs for Excel'

    # Standard and class modules
    foreach ($f in Get-ChildItem "$src\*" -Include *.bas, *.cls -File) {
        $copy = Join-Path $tmp $f.Name
        [IO.File]::WriteAllText($copy, (Get-VbaText $f.FullName), [Text.Encoding]::ASCII)
        [void]$proj.VBComponents.Import($copy)
        Write-Host "  imported $($f.Name)"
    }

    # UserForms: created empty, code added from *.form.vba (controls are built at run time)
    foreach ($f in Get-ChildItem "$src\*.form.vba" -File) {
        $name = $f.Name -replace '\.form\.vba$', ''
        $comp = $proj.VBComponents.Add(3)          # vbext_ct_MSForm
        $comp.Name = $name
        try { $comp.Properties.Item('Caption').Value = $name } catch {}
        if ($name -eq 'frmOTBar') {
            try { $comp.Properties.Item('ShowModal').Value = $false } catch {}
            try { $comp.Properties.Item('StartUpPosition').Value = 0 } catch {}
        }
        $cm = $comp.CodeModule
        if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
        $cm.AddFromString((Get-VbaText $f.FullName))
        Write-Host "  created form $name"
    }

    # ThisWorkbook
    $doc = $proj.VBComponents.Item($wb.CodeName)
    $cm = $doc.CodeModule
    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
    $cm.AddFromString((Get-VbaText (Join-Path $src 'ThisWorkbook.doc.vba')))

    # Microsoft Forms 2.0 reference (normally added with the first UserForm)
    $hasForms = $false
    foreach ($r in $proj.References) { if ($r.Name -eq 'MSForms') { $hasForms = $true } }
    if (-not $hasForms) { [void]$proj.References.AddFromGuid('{0D452EE1-E08F-101A-852E-02608C4D0BB4}', 2, 0) }

    if (-not $SkipCompile) {
        # Debug > Compile. A compile error opens a message box that would block
        # this script, so a watchdog job reads and closes any dialog Excel shows.
        $xlPid = (Get-Process EXCEL | Where-Object { $_.MainWindowHandle -eq [IntPtr]$xl.Hwnd } | Select-Object -First 1).Id
        if (-not $xlPid) {
            . $tools
            [uint32]$procOut = 0; [void][OTWin]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procOut); $xlPid = $procOut
        }
        $job = Start-Job -ArgumentList $xlPid, $tools -ScriptBlock {
            param($procId, $toolsPath)
            . $toolsPath
            for ($i = 0; $i -lt 600; $i++) {
                $d = [OTWin]::Dialogs([uint32]$procId, $true)
                if ($d.Count -gt 0) { $d; return }
                Start-Sleep -Milliseconds 100
            }
        }
        Start-Sleep -Milliseconds 500
        $vbe = $xl.VBE
        $vbe.ActiveVBProject = $proj
        $ctl = $vbe.CommandBars.FindControl(1, 578)
        $ctl.Execute()
        # Execute() can return before the compile finishes: wait for either a
        # greyed-out Compile command (success) or a dialog (compile error).
        $dialogs = $null
        $compiled = $false
        $deadline = (Get-Date).AddSeconds(45)
        while ((Get-Date) -lt $deadline) {
            $dialogs = Receive-Job $job -Keep
            if ($dialogs -or $job.State -ne 'Running') { break }
            try { if (-not $ctl.Enabled) { $compiled = $true; break } } catch {}
            Start-Sleep -Milliseconds 250
        }
        Stop-Job $job
        if (-not $dialogs) { $dialogs = Receive-Job $job }
        Remove-Job $job -Force
        try { $vbe.MainWindow.Visible = $false } catch {}
        if ($dialogs) {
            $where = ''
            try {
                $pane = $vbe.ActiveCodePane
                $sl = 0; $sc = 0; $el = 0; $ec = 0
                $pane.GetSelection([ref]$sl, [ref]$sc, [ref]$el, [ref]$ec)
                $where = "$($pane.CodeModule.Parent.Name) line $sl`: $($pane.CodeModule.Lines($sl, 1).Trim())"
            } catch {}
            throw "VBA compile failed: $($dialogs -join ' / ') -- $where"
        }
        # After a clean compile Excel greys out Debug > Compile.
        if (-not $compiled) { throw "VBA compile did not finish (Debug > Compile is still enabled)." }
        Write-Host "  compiled OK"
    }

    # Name shown in Excel's Add-ins dialog
    try {
        $props = $wb.BuiltinDocumentProperties
        foreach ($pair in @(@('Title', 'Workbook Tabs'), @('Comments', 'Tabs for your open workbooks, written in VBA.'))) {
            $prop = [System.__ComObject].InvokeMember('Item', 'GetProperty', $null, $props, @($pair[0]))
            [void][System.__ComObject].InvokeMember('Value', 'SetProperty', $null, $prop, @($pair[1]))
        }
    } catch { Write-Warning "Could not set document properties: $_" }

    $wb.SaveAs($OutFile, 55)                    # xlOpenXMLAddIn
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# Add the ribbon (customUI14.xml) to the package, and drop the author and
# company names Excel writes into the file properties.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
function Get-ZipText($zip, [string]$name) {
    $r = New-Object IO.StreamReader($zip.GetEntry($name).Open())
    try { $r.ReadToEnd() } finally { $r.Close() }
}
function Set-ZipText($zip, [string]$name, [string]$text) {
    $old = $zip.GetEntry($name)
    if ($old) { $old.Delete() }
    $w = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding($false)))
    try { $w.Write($text) } finally { $w.Close() }
}
$zip = [IO.Compression.ZipFile]::Open($OutFile, 'Update')
try {
    Set-ZipText $zip 'customUI/customUI14.xml' ([IO.File]::ReadAllText((Join-Path $src 'customUI14.xml')))

    $rel = '<Relationship Id="rIdWorkbookTabsUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
    Set-ZipText $zip '_rels/.rels' ((Get-ZipText $zip '_rels/.rels').Replace('</Relationships>', "$rel</Relationships>"))

    $core = Get-ZipText $zip 'docProps/core.xml'
    $core = $core -replace '<dc:creator>[^<]*</dc:creator>', '' -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', ''
    Set-ZipText $zip 'docProps/core.xml' $core

    $app = Get-ZipText $zip 'docProps/app.xml'
    $app = $app -replace '<Company>[^<]*</Company>', '<Company></Company>' -replace '<Manager>[^<]*</Manager>', ''
    Set-ZipText $zip 'docProps/app.xml' $app
}
finally { $zip.Dispose() }

Write-Host "Built $OutFile"
