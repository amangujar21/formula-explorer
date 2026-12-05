<#
.SYNOPSIS
  End-to-end tests: builds a sample model in a hidden Excel, loads a copy of
  FormulaExplorer.xlam and checks precedents, dependents and the form.
  Run build.ps1 first.
#>
param(
    # Add-in to test (default: FormulaExplorer.xlam in the project folder)
    [string]$AddInPath
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$work = Join-Path ([IO.Path]::GetTempPath()) ("fe-test-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $work | Out-Null
$addin = Join-Path $work 'FormulaExplorer.xlam'
if (-not $AddInPath) { $AddInPath = Join-Path $root 'FormulaExplorer.xlam' }
Copy-Item $AddInPath $addin

$testBas = Join-Path $work 'modFETests.bas'
$t = ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'modFETests.bas')) -replace "`r`n", "`n") -replace "`n", "`r`n"
[IO.File]::WriteAllText($testBas, $t, [Text.Encoding]::ASCII)

Add-Type -Namespace FE -Name Win32 -MemberDefinition @'
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
'@ -ErrorAction SilentlyContinue

$excel = New-Object -ComObject Excel.Application
[uint32]$excelPid = 0
[void][FE.Win32]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
# Watchdog: a VBA compile/run-time error dialog in a hidden Excel blocks forever.
# Capture its text, then kill only this test's Excel instance.
$dialogLog = Join-Path $work 'vba-dialog.txt'
$watchdog = Start-Job -ArgumentList $excelPid, $dialogLog {
    param($p, $log)
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
    $cond = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty, [int]$p)
    for ($i = 0; $i -lt 150; $i++) {
        Start-Sleep 2
        foreach ($w in [Windows.Automation.AutomationElement]::RootElement.FindAll('Children', $cond)) {
            if ($w.Current.Name -eq 'Microsoft Visual Basic' -or $w.Current.Name -eq 'Microsoft Visual Basic for Applications') {
                $txt = foreach ($e in $w.FindAll('Descendants', [Windows.Automation.Condition]::TrueCondition)) { $e.Current.Name }
                ($txt -join ' | ') | Set-Content $log
                Stop-Process -Id $p -Force; return
            }
        }
    }
    Stop-Process -Id $p -Force -ErrorAction SilentlyContinue
}

$script:fail = 0
function Check([string]$what, [string]$text, [string[]]$mustContain, [string[]]$mustNotContain = @()) {
    $bad = @()
    foreach ($m in $mustContain)    { if (-not $text.Contains($m)) { $bad += "missing '$m'" } }
    foreach ($m in $mustNotContain) { if ($text.Contains($m))      { $bad += "unexpected '$m'" } }
    if ($bad.Count) { $script:fail++; Write-Host "FAIL $what : $($bad -join '; ')" -ForegroundColor Red; Write-Host $text }
    else            { Write-Host "ok   $what" -ForegroundColor Green }
}

try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $ab = $excel.Workbooks.Open($addin)
    [void]$ab.VBProject.VBComponents.Import($testBas)

    # ---------------- sample model ----------------
    $wb = $excel.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add() }
    $inp = $wb.Worksheets.Item(1); $inp.Name = 'Inputs'
    $calc = $wb.Worksheets.Item(2); $calc.Name = 'Calc Sheet'

    $inp.Range('B1').Value2 = 100
    $inp.Range('B2').Value2 = 0.2
    [void]$wb.Names.Add('TaxRate', '=Inputs!$B$2')
    [void]$calc.Names.Add('LocalRate', '=Inputs!$B$1')        # sheet-scoped

    $inp.Range('D1:F1').Value2 = [object[]]@('Rate', 'Amount', 'Total')
    $inp.Range('D2').Value2 = 2; $inp.Range('E2').Value2 = 10
    $inp.Range('D3').Value2 = 3; $inp.Range('E3').Value2 = 20
    $lo = $inp.ListObjects.Add(1, $inp.Range('D1:F3'), $null, 1); $lo.Name = 'tblRates'
    $inp.Range('F2').Formula = '=[@Rate]*[@Amount]'

    $calc.Range('A1').Formula  = '=Inputs!B1*(1+TaxRate)'
    $calc.Range('A2').Formula  = '=SUM(A1,Inputs!B1:B2)+LOG10(100)'
    $calc.Range('A3').Formula  = '=IF(A1>0,"Sheet9!Z1 is text",A2)'
    $calc.Range('A4').Formula2 = '=LET(x,A1,x*2)'
    $calc.Range('A5').Formula  = '=SUM(tblRates[Amount])'
    $calc.Range('A6').Formula2 = '=SEQUENCE(3)'
    $calc.Range('A10').Formula2 = '=SUM(A6#)'
    $calc.Range('A11').Formula = '=Inputs!$B$1+''Calc Sheet''!A1'
    $calc.Range('A12').Formula = '=SUM(Inputs!B:B)'
    $calc.Range('A13').Formula = '=LocalRate*2'
    $calc.Range('A14').Formula = '=Inputs!B1+1'
    $calc.Range('A16').Formula = '=#REF!+1'
    $calc.Range('A17').Formula = '=SUMPRODUCT({1,2,3},{4,5,6})+A1'
    $calc.Activate()

    $M = "'FormulaExplorer.xlam'!"
    function Prec($rng) { $excel.Run($M + 'FE_Precedents', $rng) }
    function Deps($rng) { $excel.Run($M + 'FE_Dependents', $rng) }
    function Form($rng, $keys) { $excel.Run($M + 'FE_FormSnapshot', $rng, $keys) }
    function Tree($rng) { $excel.Run($M + 'FE_Tree', $rng) }
    function P($addr) { Prec $calc.Range($addr) }

    Check 'cross-sheet + workbook name' (P 'A1') @('Cell | Inputs!B1 | Inputs!B1 | 100', 'Name | TaxRate | Inputs!B2 | 0.2')
    Check 'range, function names skipped' (P 'A2') @('Cell | A1 | A1 | 120', 'Range | Inputs!B1:B2 | Inputs!B1:B2 | 2 cells') @('LOG10')
    Check 'string literal ignored' (P 'A3') @('Cell | A1 |', 'Cell | A2 |') @('Sheet9', 'Z1')
    Check 'LET variable ignored' (P 'A4') @('Cell | A1 |') @('| x |')
    Check 'structured reference' (P 'A5') @('Table | tblRates[Amount] | Inputs!E2:E3 | 2 cells, sum 30')
    Check 'spill reference' (P 'A10') @('Spill | A6# | A6:A8 | 3 cells, sum 6')
    Check 'self-qualified + dedupe' (P 'A11') @("Cell | Inputs!`$B`$1 | Inputs!B1", "Cell | 'Calc Sheet'!A1 | A1")
    Check 'whole column' (P 'A12') @('Range | Inputs!B:B | Inputs!B:B')
    Check 'sheet-scoped name' (P 'A13') @('Name | LocalRate | Inputs!B1 | 100')
    Check '#REF! reported' (P 'A16') @('Broken | #REF!')
    Check 'array constant skipped' (P 'A17') @('Cell | A1 |') @('| 1 |', '| 4 |')
    $tp = Prec $inp.Range('F2')
    Check 'this-row cells' $tp @('| D2 |', '| E2 |') @('D2:D3')

    # Dependents
    $d = Deps $inp.Range('B1')
    Check 'dependents across sheets' $d @("'Calc Sheet'!A1", "'Calc Sheet'!A2", "'Calc Sheet'!A11", "'Calc Sheet'!A12", "'Calc Sheet'!A13", "'Calc Sheet'!A14")
    $d = Deps $inp.Range('B2')
    Check 'dependents via name' $d @("'Calc Sheet'!A1")
    $d = Deps $calc.Range('A1')
    Check 'same-sheet dependents' $d @('| A2 |', '| A3 |', '| A4 |', '| A11 |', '| A17 |')
    $inp.Activate()
    $d = Deps $calc.Range('A1')
    Check 'same-sheet dependents (sheet not active)' $d @('| A2 |', '| A3 |', '| A11 |')
    $calc.Activate()

    # Tree decomposition (Component | Value | Range Address | highlighted text)
    $t = Tree $calc.Range('A1')
    Check 'tree: root + operators' $t @(
        'Initial selection: A1 | 120 | A1 | Inputs!B1*(1+TaxRate)',
        "  Inputs!B1*(1+TaxRate) | 120 |  |",
        "    Inputs!B1 | 100 | 'Inputs'!B1 | Inputs!B1",
        "    1+TaxRate | 1.2 | 'Inputs'!B2 | 1+TaxRate",
        "      1 | 1 |  | 1",
        "      TaxRate | 0.2 | 'Inputs'!B2 | TaxRate")
    $t = Tree $calc.Range('A2')
    Check 'tree: functions and arguments' $t @(
        '    SUM | 220.2 |  | SUM(A1,Inputs!B1:B2)',
        '      A1 | 120 | A1 | A1',
        "      Inputs!B1:B2 | <array> | 'Inputs'!B1:B2 | Inputs!B1:B2",
        '    LOG10 | 2 |  | LOG10(100)')
    $t = Tree $calc.Range('A3')
    Check 'tree: comparison and strings' $t @('  IF | Sheet9!Z1 is text |', '    A1>0 | TRUE | A1 |', '      0 | 0 |', '    "Sheet9!Z1 is text" | Sheet9!Z1 is text |', '    A2 | 222.2 | A2 |')
    Check 'tree: error value' (Tree $calc.Range('A16')) @('Initial selection: A16 | #REF! |')
    $calc.Range('A19').Formula = '=-A1*2^2-(A1/4)'
    Check 'tree: unary minus and precedence' (Tree $calc.Range('A19')) @('  -A1*2^2-(A1/4) | -510 |', '    A1*2^2 | 480 | A1 |', '      2^2 | 4 |', '    A1/4 | 30 | A1 |')

    # Form: navigation, highlight and sheet selection
    $s = Form $calc.Range('A1') ''
    Check 'form: opens on root' $s @('FORMULA Inputs!B1*(1+TaxRate)', 'HIGHLIGHT Inputs!B1*(1+TaxRate)', 'SELECTED 0', 'Initial selection: A1 | 120 | A1')
    $geom = [regex]::Match($s, 'GEOM list [\d.]+,[\d.]+,([\d.]+),([\d.]+)')
    Check 'form: tree list is full size' ("{0} {1}" -f $geom.Groups[1].Value, $geom.Groups[2].Value) @() @('72 73.8')
    if ([double]$geom.Groups[1].Value -lt 400) { $script:fail++; Write-Host "FAIL tree list width $($geom.Groups[1].Value)" -ForegroundColor Red }
    # Columns fill the list (minus the scroll bar) and Component gets the most room
    $cols = [regex]::Match($s, 'COLS ([\d.]+) pt;([\d.]+) pt;([\d.]+) pt')
    $colSum = [double]$cols.Groups[1].Value + [double]$cols.Groups[2].Value + [double]$cols.Groups[3].Value
    if (-not $cols.Success -or [math]::Abs($colSum - ([double]$geom.Groups[1].Value - 15)) -gt 2 -or
        [double]$cols.Groups[1].Value -lt [double]$cols.Groups[2].Value) {
        $script:fail++; Write-Host "FAIL form: column widths $($cols.Value) for list width $($geom.Groups[1].Value)" -ForegroundColor Red
    } else { Write-Host 'ok   form: column widths' -ForegroundColor Green }
    # Opens in the top-right quarter of the work area (Win+Right, Win+Up). The form
    # reports points; this PowerShell is not DPI-aware, so the screen is in 96-dpi pixels.
    Add-Type -AssemblyName System.Windows.Forms
    $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $pos = [regex]::Match($s, 'POS ([\d.-]+),([\d.-]+),([\d.]+),([\d.]+)')
    $px = 1..4 | ForEach-Object { [double]$pos.Groups[$_].Value * 96 / 72 }
    $half = $wa.Left + $wa.Width / 2
    if (-not $pos.Success -or [math]::Abs($px[0] - $half) -gt 20 -or [math]::Abs($px[0] + $px[2] - $wa.Right) -gt 20 -or
        [math]::Abs($px[1] - $wa.Top) -gt 20 -or [math]::Abs($px[1] + $px[3] - ($wa.Top + $wa.Height / 2)) -gt 20) {
        $script:fail++; Write-Host "FAIL form: docked top right ($($pos.Value) pt, work area $wa)" -ForegroundColor Red
    } else { Write-Host 'ok   form: opens in the top-right quarter of the screen' -ForegroundColor Green }
    # Resizing the window re-flows the list
    $small = $excel.Run($M + 'FE_FormResized', $calc.Range('A1'), 600, 400)
    $g2 = [regex]::Match($small, 'GEOM list [\d.]+,([\d.]+),([\d.]+),([\d.]+) form ([\d.]+),([\d.]+)')
    $lt, $lw, $lh, $fw, $fh = 1..5 | ForEach-Object { [double]$g2.Groups[$_].Value }
    if (-not $g2.Success -or $fw -ge 600 -or [math]::Abs($lw - ($fw - 12.5)) -gt 1 -or $lt + $lh -gt $fh - 30 -or $lh -lt 100) {
        $script:fail++; Write-Host "FAIL form: resize ($($geom.Value) -> $($g2.Value))" -ForegroundColor Red
    } else { Write-Host 'ok   form: resize re-flows the list' -ForegroundColor Green }
    # Tree lines
    $s = Form $calc.Range('A2') ''
    $treeRows = @(
        '^\u25BE +Initial selection: A2 \|',
        '^ *\u2514\u2500+\u25BE +SUM\(A1,Inputs!B1:B2\)\+LOG10\(100\) \|',
        '^ +\u251C\u2500+\u25B8 +SUM \|',
        '^ +\u2514\u2500+\u25B8 +LOG10 \|')
    $bad = $treeRows | Where-Object { -not [regex]::IsMatch($s, $_, 'Multiline') }
    if ($bad) { $script:fail++; Write-Host "FAIL form: tree lines: no row like $($bad -join ', ')" -ForegroundColor Red; Write-Host $s }
    else { Write-Host 'ok   form: tree lines' -ForegroundColor Green }
    $s = Form $calc.Range('A1') 'D,D'
    Check 'form: select reference' $s @('HIGHLIGHT Inputs!B1', 'SELECTED 2', 'SHEETSEL Inputs!B1')
    $s = Form $calc.Range('A2') 'D,D,R,R,R,R'
    Check 'form: expand, drill into A1' $s @('FORMULA Inputs!B1*(1+TaxRate)', 'HIGHLIGHT Inputs!B1*(1+TaxRate)')
    $s = Form $calc.Range('A2') 'D,D,R,R,R,E'
    Check 'form: Enter drills into A1' $s @('FORMULA Inputs!B1*(1+TaxRate)', 'HIGHLIGHT Inputs!B1*(1+TaxRate)')
    $s = Form $calc.Range('A1') 'D,D,U,U'
    Check 'form: root selects the initial cell' $s @('SELECTED 0', 'SHEETSEL Calc Sheet!A1')
    $s = Form $calc.Range('A2') 'D,D,R,R,R,R,L,L'
    Check 'form: collapse, back to parent' $s @('FORMULA SUM(A1,Inputs!B1:B2)+LOG10(100)', 'HIGHLIGHT A1', 'SHEETSEL Calc Sheet!A1')
    $hid = $wb.Worksheets.Add(); $hid.Name = 'Hidden'; $hid.Range('C3').Value2 = 7; $hid.Visible = 0
    $calc.Range('A18').Formula = '=Hidden!C3*2'
    $calc.Activate()
    $s = Form $calc.Range('A18') 'D,D'
    Check 'form: unhides sheet to select' $s @('SHEETSEL Hidden!C3')
    Check 'form: sheet now visible' ([string]$hid.Visible) @('-1')

    $wb.Close($false)
    $ab.Close($false)
}
catch {
    $script:fail++
    Write-Host "ERROR: $_" -ForegroundColor Red
    Start-Sleep 3
    if (Test-Path $dialogLog) { Write-Host ("VBA dialog: " + (Get-Content $dialogLog -Raw)) -ForegroundColor Red }
}
finally {
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 500
    Get-Process -Id $excelPid -ErrorAction SilentlyContinue | Stop-Process -Force
    Stop-Job $watchdog -ErrorAction SilentlyContinue; Remove-Job $watchdog -Force -ErrorAction SilentlyContinue
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}

if ($script:fail) { Write-Host "$script:fail check(s) failed" -ForegroundColor Red; exit 1 }
Write-Host 'All checks passed' -ForegroundColor Green
