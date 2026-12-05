<#
.SYNOPSIS
  Builds FormulaExplorer.xlam (in this folder) from the text sources in src\.

.DESCRIPTION
  Uses Excel automation, at build time only, to assemble the VBA project:
    1. imports the three classes (clsFERef, clsFENode, clsFEButton) and the
       one standard module (modFormulaExplorer.bas)
    2. creates the UserForm frmFormulaExplorer and loads its code
    3. saves it as an .xlam add-in
    4. adds the "Formula Explorer" ribbon tab (customUI14.xml) to the file
  It also exports every component to dist\import\ so you can File > Import
  them into any workbook by hand.

  Needs: Excel for Windows, and File > Options > Trust Center > Macro Settings >
  "Trust access to the VBA project object model" switched on.
  The script starts its own hidden Excel and leaves your open Excel alone.
#>
[CmdletBinding()]
param(
    # Where to write the add-in (default: FormulaExplorer.xlam in this folder)
    [string]$OutFile
)

$ErrorActionPreference = 'Stop'
$root  = $PSScriptRoot
$src   = Join-Path $root 'src'
$dist  = Join-Path $root 'dist'
$imp   = Join-Path $dist 'import'
$stage = Join-Path ([IO.Path]::GetTempPath()) ("fe-build-" + [guid]::NewGuid().ToString('N'))
$out   = if ($OutFile) { [IO.Path]::GetFullPath($OutFile) } else { Join-Path $root 'FormulaExplorer.xlam' }

New-Item -ItemType Directory -Force $dist, $imp, $stage, (Split-Path $out) | Out-Null
if (Test-Path $out) { Remove-Item $out -Force }
$oldOut = Join-Path $dist 'FormulaExplorer.xlam'          # earlier builds wrote here
if (Test-Path $oldOut) { Remove-Item $oldOut -Force }

# The VBA importer wants ANSI text with CRLF line endings; normalise the sources.
function Write-Staged([string]$name) {
    $text = [IO.File]::ReadAllText((Join-Path $src $name))
    if ($text -match '[^\x00-\x7F]') { throw "$name contains non-ASCII characters; keep VBA sources ASCII." }
    # A comment ending in " _" swallows the next line (VBA line continuation).
    $n = 0
    foreach ($line in $text -split "`r?`n") {
        $n++
        $code = $line -replace '"[^"]*"', '""'
        if ($code.Contains("'") -and $code -match ' _\s*$') { throw "${name}:$n comment ends with ' _' (line continuation): $line" }
    }
    $text = ($text -replace "`r`n", "`n") -replace "`n", "`r`n"
    $path = Join-Path $stage $name
    [IO.File]::WriteAllText($path, $text, [Text.Encoding]::ASCII)
    return $path
}

Add-Type -Namespace FE -Name Win32 -MemberDefinition @'
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
'@ -ErrorAction SilentlyContinue

$excel = New-Object -ComObject Excel.Application
[uint32]$excelPid = 0
[void][FE.Win32]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false

    $wb = $excel.Workbooks.Add()
    try { $proj = $wb.VBProject; [void]$proj.VBComponents.Count }
    catch { throw "Excel refused access to the VBA project. Enable 'Trust access to the VBA project object model' in the Trust Center." }
    $proj.Name = 'FormulaExplorer'

    foreach ($f in 'clsFERef.cls', 'clsFENode.cls', 'clsFEButton.cls', 'modFormulaExplorer.bas') {
        [void]$proj.VBComponents.Import((Write-Staged $f))
    }

    $form = $proj.VBComponents.Add(3)          # vbext_ct_MSForm
    $form.Name = 'frmFormulaExplorer'
    $form.Properties.Item('Caption').Value = 'Explore Formula'
    $form.Properties.Item('StartUpPosition').Value = 2    # CenterScreen (the form re-docks itself on open)
    $cm = $form.CodeModule
    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
    $cm.AddFromString([IO.File]::ReadAllText((Write-Staged 'frmFormulaExplorer.vba')))

    $wb.SaveAs($out, 55)                       # xlOpenXMLAddIn

    Get-ChildItem $imp -File | Remove-Item -Force
    foreach ($c in 'clsFERef', 'clsFENode', 'clsFEButton', 'modFormulaExplorer', 'frmFormulaExplorer') {
        $comp = $proj.VBComponents.Item($c)
        $ext = @{ 1 = '.bas'; 2 = '.cls'; 3 = '.frm' }[[int]$comp.Type]
        $comp.Export((Join-Path $imp ($c + $ext)))
    }
    $wb.Close($false)
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 500
    if ($excelPid -ne 0) { Get-Process -Id $excelPid -ErrorAction SilentlyContinue | Stop-Process -Force }
    Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue
}

# --- Inject the ribbon ------------------------------------------------------
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$utf8 = New-Object Text.UTF8Encoding $false

function Read-Entry($zip, [string]$name) {
    $e = $zip.GetEntry($name)
    $r = New-Object IO.StreamReader($e.Open())
    try { return $r.ReadToEnd() } finally { $r.Dispose() }
}
function Write-Entry($zip, [string]$name, [string]$text) {
    $old = $zip.GetEntry($name); if ($old) { $old.Delete() }
    $w = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), $utf8)
    try { $w.Write($text) } finally { $w.Dispose() }
}

$zip = [IO.Compression.ZipFile]::Open($out, 'Update')
try {
    Write-Entry $zip 'customUI/customUI14.xml' ([IO.File]::ReadAllText((Join-Path $src 'customUI14.xml')))

    $rels = Read-Entry $zip '_rels/.rels'
    $rel  = '<Relationship Id="rIdFormulaExplorerUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
    Write-Entry $zip '_rels/.rels' ($rels -replace '</Relationships>', "$rel</Relationships>")

    $ct = Read-Entry $zip '[Content_Types].xml'
    if ($ct -notmatch 'Extension="xml"') {
        $ct = ([regex]'<Default ').Replace($ct, '<Default Extension="xml" ContentType="application/xml"/><Default ', 1)
        Write-Entry $zip '[Content_Types].xml' $ct
    }
}
finally { $zip.Dispose() }

Write-Host "Built $out"
Write-Host "Manual-import files in $imp"
