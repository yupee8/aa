@echo off
setlocal

rem ======================================================================
rem  Excel to PDF (window version)
rem  Drag and drop one or more Excel files onto this file, or double-click
rem  it and add the files in the window.
rem
rem  QUICK MODE SWITCH (change the number on the "set" line below)
rem     0 = open the window and wait until you press "Convert to PDF"
rem     1 = quick mode: open the window, convert right away with the default
rem         settings (see "Preset" in the PowerShell code to change them),
rem         and close the window by itself when everything went fine
rem ======================================================================
set "XL_QUIET=0"

rem ======================================================================
rem  This batch part only collects the dropped files and starts PowerShell.
rem  Everything else (window, page setup, export) is the PowerShell code
rem  below the marker line near the end of this file.
rem  To change options, edit the SETTINGS TABLE at the top of that code.
rem ======================================================================

rem Paths go to PowerShell through environment variables (keeps Japanese names and symbols intact)
set "XL_SELF=%~f0"

rem ---- Collect every dropped file into numbered variables XL_FILE_1, XL_FILE_2, ... (none is fine) ----
set /a XL_COUNT=0
:collect
if "%~1"=="" goto collected
set /a XL_COUNT+=1
set "XL_FILE_%XL_COUNT%=%~f1"
shift
goto collect
:collected

rem ---- Run the PowerShell code stored at the bottom of this file (-STA is needed for windows) ----
powershell -NoProfile -STA -ExecutionPolicy Bypass -Command "$s=[IO.File]::ReadAllText($env:XL_SELF); Invoke-Expression $s.Substring($s.IndexOf('#PS'+'_START'))"
set "XL_EXIT=%errorlevel%"

rem Normal use never needs this: the window reports its own problems. Only a crash of the script itself waits here.
if not "%XL_EXIT%"=="0" (
    echo.
    echo The script stopped with an error ^(exit code %XL_EXIT%^).
    pause
)
exit /b %XL_EXIT%

#PS_START
$ErrorActionPreference = 'Stop'
$nf = [System.Text.NormalizationForm]::FormKC   # folds full-width / half-width variants

# Quick mode = no questions, converts right away (switch is the XL_QUIET line at the top of this file)
$Quiet = ($env:XL_QUIET -eq '1')

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Small helpers: hide the black console window, sharp text on high-DPI screens, dark title bar and scroll bars
try {
    Add-Type -Namespace XlPdf -Name Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("kernel32.dll")] public static extern System.IntPtr GetConsoleWindow();
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool ShowWindow(System.IntPtr hWnd, int nCmdShow);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
[System.Runtime.InteropServices.DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(System.IntPtr hwnd, int attr, ref int value, int size);
[System.Runtime.InteropServices.DllImport("uxtheme.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] public static extern int SetWindowTheme(System.IntPtr hWnd, string subApp, string subIdList);
'@
    [void][XlPdf.Native]::SetProcessDPIAware()
} catch {}

function Set-Console([bool]$show) {
    try {
        $h = [XlPdf.Native]::GetConsoleWindow()
        if ($h -ne [IntPtr]::Zero) {
            $mode = 0
            if ($show) { $mode = 5 }
            [void][XlPdf.Native]::ShowWindow($h, $mode)
        }
    } catch {}
}

# Dark title bar (Windows 10 1903+ / Windows 11). Ignored where not supported.
function Set-DarkTitle($f) {
    try {
        $v = 1
        $r = [XlPdf.Native]::DwmSetWindowAttribute($f.Handle, 20, [ref]$v, 4)
        if ($r -ne 0) { [void][XlPdf.Native]::DwmSetWindowAttribute($f.Handle, 19, [ref]$v, 4) }
    } catch {}
}

# Dark scroll bars for list and text boxes. Ignored where not supported.
function Set-DarkScroll($ctl) {
    try { [void][XlPdf.Native]::SetWindowTheme($ctl.Handle, 'DarkMode_Explorer', $null) } catch {}
}

[System.Windows.Forms.Application]::EnableVisualStyles()

# =====================================================================================
#  1. SETTINGS TABLE
#     The settings area of the window is generated from this table.
#     To add, remove or reorder an option, edit only this table.
#
#       Id      internal name
#       Label   name shown in the window
#       Items   the choices, shown as toggle buttons (the FIRST one is the default)
#                 C   code the script checks
#                 S   short text on the button
#                 T   full text (shown when the mouse rests on the button)
#                 PS  (optional) Excel PageSetup properties this choice sets, for example
#                       PS = @{ Zoom = $false; FitToPagesWide = 1; FitToPagesTall = $false }
#       When    (optional) the option is only shown when this returns $true
# =====================================================================================
function Inch([double]$x) { $x * 72 }          # Excel margins are in points (1 inch = 72 points)

$isCustom = { (Get-Code 'Mode') -eq 'CUSTOM' }

$Options = @(
    @{ Id = 'Mode'; Label = 'Page setup'; Items = @(
        @{ C = 'MANUAL'; S = 'As saved in file'; T = 'Same as manual Export (files keep their own setup)' }
        @{ C = 'CUSTOM'; S = 'Custom';           T = 'Custom (set the options that appear below)' }
    ) }
    @{ Id = 'Sheets'; Label = 'Sheets'; Items = @(
        @{ C = 'WHOLE';  S = 'Whole workbook'; T = 'Entire workbook' }
        @{ C = 'ASK';    S = 'Pick per file';  T = 'Selection (a list opens for each file, you tick the sheets)' }
        @{ C = 'SAME';   S = 'Same for all';   T = 'Selection (same sheets for every file, typed once)' }
        @{ C = 'ACTIVE'; S = 'Active sheets';  T = 'Active sheets (as saved in each file)' }
    ) }
    @{ Id = 'Paper'; Label = 'Paper'; When = $isCustom; Items = @(
        @{ C = 'A4'; S = 'A4'; T = 'A4'; PS = @{ PaperSize = 9 } }
        @{ C = 'A3'; S = 'A3'; T = 'A3'; PS = @{ PaperSize = 8 } }
    ) }
    @{ Id = 'Orient'; Label = 'Orientation'; When = $isCustom; Items = @(
        @{ C = 'PORTRAIT';  S = 'Portrait';  T = 'Portrait';  PS = @{ Orientation = 1 } }
        @{ C = 'LANDSCAPE'; S = 'Landscape'; T = 'Landscape'; PS = @{ Orientation = 2 } }
    ) }
    @{ Id = 'Margins'; Label = 'Margins'; When = $isCustom; Items = @(
        @{ C = 'NORMAL'; S = 'Normal'; T = 'Normal  (L/R 0.7", T/B 0.75", header/footer 0.3")'; PS = @{ LeftMargin = (Inch 0.7);  RightMargin = (Inch 0.7);  TopMargin = (Inch 0.75); BottomMargin = (Inch 0.75); HeaderMargin = (Inch 0.3); FooterMargin = (Inch 0.3) } }
        @{ C = 'NARROW'; S = 'Narrow'; T = 'Narrow  (L/R 0.25", T/B 0.75", header/footer 0.3")'; PS = @{ LeftMargin = (Inch 0.25); RightMargin = (Inch 0.25); TopMargin = (Inch 0.75); BottomMargin = (Inch 0.75); HeaderMargin = (Inch 0.3); FooterMargin = (Inch 0.3) } }
        @{ C = 'WIDE';   S = 'Wide';   T = 'Wide  (L/R 1", T/B 1", header/footer 0.5")'; PS = @{ LeftMargin = (Inch 1);    RightMargin = (Inch 1);    TopMargin = (Inch 1);    BottomMargin = (Inch 1);    HeaderMargin = (Inch 0.5); FooterMargin = (Inch 0.5) } }
    ) }
    @{ Id = 'Center'; Label = 'Center on page'; When = $isCustom; Items = @(
        @{ C = 'KEEP'; S = 'Keep';       T = "Keep each sheet's own setting"; PS = @{} }
        @{ C = 'H';    S = 'Horizontal'; T = 'Horizontally'; PS = @{ CenterHorizontally = $true;  CenterVertically = $false } }
        @{ C = 'V';    S = 'Vertical';   T = 'Vertically';   PS = @{ CenterHorizontally = $false; CenterVertically = $true } }
        @{ C = 'HV';   S = 'Both';       T = 'Both horizontally and vertically'; PS = @{ CenterHorizontally = $true;  CenterVertically = $true } }
        @{ C = 'NONE'; S = 'Neither';    T = 'Neither';      PS = @{ CenterHorizontally = $false; CenterVertically = $false } }
    ) }
    @{ Id = 'Scaling'; Label = 'Scaling'; When = $isCustom; Items = @(
        @{ C = 'FITSHEET'; S = 'Fit sheet';   T = 'Fit sheet on one page';       PS = @{ Zoom = $false; FitToPagesWide = 1;       FitToPagesTall = 1 } }
        @{ C = 'FITCOLS';  S = 'Fit columns'; T = 'Fit all columns on one page'; PS = @{ Zoom = $false; FitToPagesWide = 1;       FitToPagesTall = $false } }
        @{ C = 'FITROWS';  S = 'Fit rows';    T = 'Fit all rows on one page';    PS = @{ Zoom = $false; FitToPagesWide = $false;  FitToPagesTall = 1 } }
        @{ C = 'NONE';     S = '100%';        T = 'No scaling (100%)';           PS = @{ Zoom = 100 } }
    ) }
    @{ Id = 'Color'; Label = 'Print'; When = $isCustom; Items = @(
        @{ C = 'COLOR'; S = 'Color'; T = 'Colored';         PS = @{ BlackAndWhite = $false } }
        @{ C = 'BW';    S = 'B&W';   T = 'Black and white'; PS = @{ BlackAndWhite = $true } }
    ) }
    @{ Id = 'Comments'; Label = 'Comments'; When = $isCustom; Items = @(
        @{ C = 'NONE';    S = 'None';     T = 'None';                                PS = @{ PrintComments = -4142 } }
        @{ C = 'INPLACE'; S = 'On sheet'; T = 'As displayed on sheet (notes only)';  PS = @{ PrintComments = 16 } }
        @{ C = 'END';     S = 'At end';   T = 'At end of sheet';                     PS = @{ PrintComments = 1 } }
    ) }
)

# Starting choice of an option, by its code, for the window AND for quick mode.
# Options not listed here start on their first item.
# Example: $Preset = @{ Mode = 'CUSTOM'; Paper = 'A3'; Orient = 'LANDSCAPE'; Scaling = 'FITCOLS' }
$Preset = @{ }

# Current choice of every option = position in its Items list (0 = first item)
$Cfg = @{}
foreach ($o in $Options) {
    $Cfg[$o.Id] = 0
    if ($Preset.ContainsKey($o.Id)) {
        for ($i = 0; $i -lt $o.Items.Count; $i++) {
            if ($o.Items[$i].C -eq $Preset[$o.Id]) { $Cfg[$o.Id] = $i }
        }
    }
}

# Small shared state for the window
$UI = @{ Shared = $null; Busy = $false }

# PageSetup properties that a chart sheet does not have (ignored there instead of failing)
$SheetOnlyProps = @('Zoom', 'FitToPagesWide', 'FitToPagesTall', 'PrintComments')

$okExt = @('.xls', '.xlsx', '.xlsm', '.xlsb', '.xltx', '.xltm', '.csv')

# =====================================================================================
#  2. SETTINGS HELPERS
# =====================================================================================
function Get-Code([string]$id) {
    foreach ($o in $Options) {
        if ($o.Id -eq $id) { return $o.Items[$Cfg[$id]].C }
    }
}

function Test-Active($o) {
    if ($o.When) { return [bool](& $o.When) }
    return $true
}

# All Excel PageSetup properties to set, collected from the active options. Empty = leave the files alone
function Get-PageSetupValues {
    $vals = @{}
    foreach ($o in $Options) {
        if (-not (Test-Active $o)) { continue }
        $item = $o.Items[$Cfg[$o.Id]]
        if ($item.ContainsKey('PS')) {
            foreach ($k in $item.PS.Keys) { $vals[$k] = $item.PS[$k] }
        }
    }
    return $vals
}

# Short text of the chosen page setup, for the progress output
function Get-PageSetupText {
    $parts = @()
    foreach ($o in $Options) {
        if (-not (Test-Active $o)) { continue }
        $item = $o.Items[$Cfg[$o.Id]]
        if ($item.ContainsKey('PS')) { $parts += ($item.T -replace '\s*\(.*$', '') }
    }
    return ($parts -join ', ')
}

# =====================================================================================
#  3. LOOK AND WINDOW HELPERS
# =====================================================================================
function Rgb([int]$r, [int]$g, [int]$b) { [System.Drawing.Color]::FromArgb($r, $g, $b) }

# Colours of the dark theme (change them here)
$Pal = @{
    Bg       = (Rgb 32 32 32)       # window
    Field    = (Rgb 24 24 24)       # file list, log
    Btn      = (Rgb 52 52 52)       # toggle / button
    BtnHover = (Rgb 68 68 68)
    Off      = (Rgb 58 58 58)       # disabled main button
    Text     = (Rgb 228 228 228)
    Muted    = (Rgb 140 140 140)
    BtnText  = (Rgb 190 190 190)
    Accent   = (Rgb 0 103 192)
    AccentHi = (Rgb 20 122 214)
    Ok       = (Rgb 108 203 95)
    Err      = (Rgb 240 113 120)
    Warn     = (Rgb 229 192 123)
    Head     = (Rgb 97 175 239)
}

$UIFont   = New-Object System.Drawing.Font('Segoe UI', 8)   # font size of the whole window
$MonoFont = New-Object System.Drawing.Font('Consolas', 8)    # font size of the log

# Pixels for a 96-DPI design value, so the layout follows the Windows display scaling.
# $Compact shrinks every size, gap and button together (1 = normal, smaller = tighter).
$Compact = 0.88
$gfx = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
$Scale = $gfx.DpiX / 96 * $Compact
$gfx.Dispose()
function Px([double]$v) { [int][Math]::Round($v * $Scale) }
function Pt([double]$x, [double]$y) { New-Object System.Drawing.Point((Px $x), (Px $y)) }
function Sz([double]$w, [double]$h) { New-Object System.Drawing.Size((Px $w), (Px $h)) }
function Get-TextWidth([string]$t) { [System.Windows.Forms.TextRenderer]::MeasureText($t, $UIFont).Width }

# Flat dark button. Fixed position / size (used in the small dialogs)
function New-DarkButton([string]$text, [double]$x, [double]$y, [double]$w, [double]$h, [bool]$primary = $false) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text      = $text
    $b.Location  = Pt $x $y
    $b.Size      = Sz $w $h
    $b.FlatStyle = 'Flat'
    $b.FlatAppearance.BorderSize = 0
    $b.ForeColor = $Pal.Text
    $b.UseVisualStyleBackColor = $false
    if ($primary) {
        $b.BackColor = $Pal.Accent
        $b.FlatAppearance.MouseOverBackColor = $Pal.AccentHi
    }
    else {
        $b.BackColor = $Pal.Btn
        $b.FlatAppearance.MouseOverBackColor = $Pal.BtnHover
    }
    return $b
}

# Small dark dialog window
function New-DarkForm([string]$title, [double]$w, [double]$h) {
    $d = New-Object System.Windows.Forms.Form
    $d.Text            = $title
    $d.AutoScaleMode   = 'None'
    $d.Font            = $UIFont
    $d.BackColor       = $Pal.Bg
    $d.ForeColor       = $Pal.Text
    $d.StartPosition   = 'CenterParent'
    $d.FormBorderStyle = 'FixedDialog'
    $d.MaximizeBox     = $false
    $d.MinimizeBox     = $false
    $d.ShowInTaskbar   = $false
    $d.ClientSize      = Sz $w $h
    $d.Add_HandleCreated({ Set-DarkTitle $this })
    return $d
}

function Show-Msg([string]$text, [string]$icon = 'Information') {
    [void][System.Windows.Forms.MessageBox]::Show($form, $text, 'Excel to PDF', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]$icon)
}

# Add a line to the log box (colour by kind) and let the window repaint
function Write-Log([string]$text, [string]$kind = '') {
    $color = switch ($kind) {
        'ok'    { $Pal.Ok }
        'err'   { $Pal.Err }
        'warn'  { $Pal.Warn }
        'head'  { $Pal.Head }
        default { $Pal.Text }
    }
    $log.SelectionStart  = $log.TextLength
    $log.SelectionLength = 0
    $log.SelectionColor  = $color
    $log.AppendText($text + "`r`n")
    $log.SelectionColor  = $Pal.Text
    $log.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

# Thin progress line under the settings
function Set-Progress([int]$done, [int]$total) {
    $w = 0
    if ($total -gt 0) { $w = [int]($barBack.ClientSize.Width * $done / $total) }
    $barFill.Width = $w
    [System.Windows.Forms.Application]::DoEvents()
}

# Show / hide / enable controls to match the current state (settings, busy, number of files)
function Update-Ui {
    $idle = -not $UI.Busy
    foreach ($o in $Options) {
        $r = $Ctl[$o.Id].Row
        $r.Visible = [bool](Test-Active $o)
        $r.Enabled = ($idle -and (-not $Quiet))
    }
    $n = $lst.Items.Count
    $lblFiles.Text = ('FILES  ({0})     drag and drop more files here' -f $n)
    $btnAdd.Enabled    = $idle
    $btnRemove.Enabled = $idle
    $btnClear.Enabled  = $idle
    $btnGo.Enabled     = ($idle -and $n -gt 0)
    if ($btnGo.Enabled) { $btnGo.BackColor = $Pal.Accent } else { $btnGo.BackColor = $Pal.Off }
    if ($UI.Busy) { $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor }
    else          { $form.Cursor = [System.Windows.Forms.Cursors]::Default }
}

# Add files to the list (used by drag and drop, the Add button and the files dropped on the .bat)
function Add-Files($paths) {
    if ($UI.Busy) { return }
    foreach ($p in @($paths)) {
        if (-not $p) { continue }
        $nm  = [System.IO.Path]::GetFileName($p)
        $ext = [System.IO.Path]::GetExtension($p).ToLowerInvariant()

        if (-not (Test-Path -LiteralPath $p -PathType Leaf)) {
            Write-Log ('Skipping: ' + $nm + '   (not a file)') 'warn'
            continue
        }
        if ($nm.StartsWith('~$', [System.StringComparison]::Ordinal) -or ($okExt -notcontains $ext)) {
            Write-Log ('Skipping: ' + $nm + '   (not an Excel file)') 'warn'
            continue
        }
        $dup = $false
        foreach ($it in $lst.Items) { if ([string]$it -ieq $p) { $dup = $true } }
        if (-not $dup) { [void]$lst.Items.Add($p) }
    }
    Update-Ui
}

# =====================================================================================
#  4. SHEET HELPERS
# =====================================================================================
function Release($o) {
    if ($o) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
}

# Returns the 1-based position of a sheet by name (0 = not found)
function Find-SheetByName([string]$token, [string[]]$names, [string[]]$normNames) {
    for ($i = 0; $i -lt $names.Count; $i++) {
        if ($names[$i] -ieq $token) { return ($i + 1) }
    }
    $nt = $token.Normalize($nf)
    for ($i = 0; $i -lt $normNames.Count; $i++) {
        if ($normNames[$i] -ieq $nt) { return ($i + 1) }
    }
    return 0
}

# Understands: 5   1,3   1-4   9-3   2,5-7   SheetName   Name1,Name2   (full-width digits / commas / dashes too)
function Resolve-Selection([string]$text, [string[]]$names) {
    $count     = $names.Count
    $normNames = @($names | ForEach-Object { $_.Normalize($nf) })
    $idx  = New-Object 'System.Collections.Generic.List[int]'
    $errs = New-Object 'System.Collections.Generic.List[string]'

    # The whole input may itself be a sheet name (e.g. a name containing a comma or a dash)
    $whole = Find-SheetByName $text.Trim() $names $normNames
    if ($whole -gt 0) {
        $idx.Add($whole)
    }
    else {
        foreach ($raw in ($text -split '[,\uFF0C\u3001;\uFF1B]')) {
            $tok = $raw.Trim()
            if ($tok -eq '') { continue }

            # Normalised copy used only for number / range detection
            $norm = $tok.Normalize($nf)
            $norm = $norm -replace '[\u2010-\u2015\u2212\u30FC]', '-'
            $norm = $norm -replace '\s', ''

            if ($norm -match '^[0-9]{1,6}$') {
                $n = [int]$norm
                if ($n -ge 1 -and $n -le $count) { $idx.Add($n); continue }
            }
            elseif ($norm -match '^([0-9]{1,6})-([0-9]{1,6})$') {
                $a = [int]$Matches[1]
                $b = [int]$Matches[2]
                $lo = [Math]::Min($a, $b)
                $hi = [Math]::Max($a, $b)
                if ($lo -ge 1 -and $hi -le $count) {
                    for ($k = $lo; $k -le $hi; $k++) { $idx.Add($k) }
                    continue
                }
            }

            $byName = Find-SheetByName $tok $names $normNames
            if ($byName -gt 0) { $idx.Add($byName) } else { $errs.Add($tok) }
        }
    }

    [pscustomobject]@{
        Indexes = @($idx | Sort-Object -Unique)
        Errors  = @($errs)
    }
}

# Sheet names and visibility of an open workbook
function Get-SheetInfo($wb) {
    $names = @()
    $vis   = @()
    for ($i = 1; $i -le [int]$wb.Sheets.Count; $i++) {
        $sh = $wb.Sheets.Item($i)
        $names += [string]$sh.Name
        try { $vis += [int]$sh.Visible } catch { $vis += -1 }
        $sh = $null
    }
    [pscustomobject]@{ Names = $names; Vis = $vis }
}

# Positions of the sheet(s) that were active (selected) when the file was saved = manual Export default
function Get-ActiveSheetIndexes($wb) {
    $found = @()
    try {
        foreach ($s in $wb.Windows.Item(1).SelectedSheets) { $found += [int]$s.Index }
    } catch {}
    if ($found.Count -eq 0) {
        try { $found = @([int]$wb.ActiveSheet.Index) } catch {}
    }
    return @($found | Sort-Object -Unique)
}

# "Pick the sheets" window for one file. Returns @{ Skip; Selected }  (Selected = $null means whole workbook)
function Show-SheetPicker([string]$fileName, $wb, $info) {
    $names = $info.Names
    $vis   = $info.Vis
    $count = $names.Count

    $dlg = New-DarkForm 'Choose sheets' 520 440

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = Pt 14 12
    $lbl.Size     = Sz 492 20
    $lbl.Text     = $fileName
    $lbl.UseMnemonic = $false
    $dlg.Controls.Add($lbl)

    $hint = New-Object System.Windows.Forms.Label
    $hint.Location  = Pt 14 32
    $hint.Size      = Sz 492 18
    $hint.ForeColor = $Pal.Muted
    $hint.Text      = '[H V] = "Center on page" now set in the file'
    $dlg.Controls.Add($hint)

    $clb = New-Object System.Windows.Forms.CheckedListBox
    $clb.Location     = Pt 14 58
    $clb.Size         = Sz 492 300
    $clb.CheckOnClick = $true
    $clb.BorderStyle  = 'None'
    $clb.BackColor    = $Pal.Field
    $clb.ForeColor    = $Pal.Text
    $clb.Font         = $MonoFont
    $clb.Add_HandleCreated({ Set-DarkScroll $this })
    $dlg.Controls.Add($clb)

    for ($i = 1; $i -le $count; $i++) {
        $cen = '[? ?]'
        try {
            $ps = $wb.Sheets.Item($i).PageSetup
            $h = '-'; $v = '-'
            if ($ps.CenterHorizontally) { $h = 'H' }
            if ($ps.CenterVertically)   { $v = 'V' }
            $cen = '[{0} {1}]' -f $h, $v
            Release $ps
            $ps = $null
        } catch {}

        $tag = ''
        if ($vis[$i - 1] -eq 0)     { $tag = '  (hidden)' }
        elseif ($vis[$i - 1] -eq 2) { $tag = '  (very hidden)' }
        $isVisible = ($vis[$i - 1] -eq -1)
        [void]$clb.Items.Add(('{0,3}  {1}  {2}{3}' -f $i, $cen, $names[$i - 1], $tag), $isVisible)
    }

    $btnAll  = New-DarkButton 'All'  14 372 60 28
    $btnNone = New-DarkButton 'None' 80 372 60 28
    $btnOk   = New-DarkButton 'Export' 322 400 90 30 $true
    $btnSkip = New-DarkButton 'Skip file' 416 400 90 30
    $btnSkip.DialogResult = [System.Windows.Forms.DialogResult]::Ignore
    foreach ($b in @($btnAll, $btnNone, $btnOk, $btnSkip)) { $dlg.Controls.Add($b) }
    $dlg.CancelButton = $btnSkip

    $btnAll.Add_Click({  for ($k = 0; $k -lt $clb.Items.Count; $k++) { $clb.SetItemChecked($k, $true)  } }.GetNewClosure())
    $btnNone.Add_Click({ for ($k = 0; $k -lt $clb.Items.Count; $k++) { $clb.SetItemChecked($k, $false) } }.GetNewClosure())
    $btnOk.Add_Click({
        if ($clb.CheckedIndices.Count -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show($dlg, 'Tick at least one sheet, or press "Skip file".', 'Excel to PDF', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        }
        else {
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
        }
    }.GetNewClosure())

    $answer = $dlg.ShowDialog($form)

    $result = @{ Skip = $false; Selected = $null }
    if ($answer -ne [System.Windows.Forms.DialogResult]::OK) {
        $result.Skip = $true
    }
    else {
        $checked = @()
        foreach ($ix in $clb.CheckedIndices) { $checked += ([int]$ix + 1) }
        $visible = @()
        for ($k = 0; $k -lt $count; $k++) { if ($vis[$k] -eq -1) { $visible += ($k + 1) } }
        # Exactly the visible sheets ticked = same as the whole workbook
        if (($checked -join ',') -ne ($visible -join ',')) { $result.Selected = $checked }
    }
    $dlg.Dispose()
    return $result
}

# "Same sheets for every file": ask once, the answer is kept in $UI.Shared. Returns $false when cancelled
function Read-SharedChoice {
    $dlg = New-DarkForm 'Same sheets for every file' 480 230

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = Pt 14 12
    $lbl.Size     = Sz 452 126
    $lbl.Text     = ('Type the sheets to export. The choice is applied to each file separately.' + "`r`n`r`n" +
                     '   5     1,3     1-4     2,5-7      (sheet numbers, 9-3 works like 3-9)' + "`r`n" +
                     '   Summary     or     Summary,Data      (sheet names, Japanese is fine)' + "`r`n`r`n" +
                     'Leave empty = whole workbook for every file.')
    $dlg.Controls.Add($lbl)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Location    = Pt 14 144
    $txt.Size        = Sz 452 24
    $txt.BorderStyle = 'FixedSingle'
    $txt.BackColor   = $Pal.Field
    $txt.ForeColor   = $Pal.Text
    $dlg.Controls.Add($txt)

    $btnOk     = New-DarkButton 'OK'     280 186 90 30 $true
    $btnCancel = New-DarkButton 'Cancel' 376 186 90 30
    $btnOk.DialogResult     = [System.Windows.Forms.DialogResult]::OK
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnOk)
    $dlg.Controls.Add($btnCancel)
    $dlg.AcceptButton = $btnOk
    $dlg.CancelButton = $btnCancel

    $answer = $dlg.ShowDialog($form)
    $go = ($answer -eq [System.Windows.Forms.DialogResult]::OK)
    if ($go -and -not [string]::IsNullOrWhiteSpace($txt.Text)) { $UI.Shared = $txt.Text }
    $dlg.Dispose()
    return $go
}

# =====================================================================================
#  5. CONVERT ONE FILE
#     Fills $res.Status (OK / SKIP / FAIL) and $res.Text. Errors are thrown to the caller.
# =====================================================================================
function Convert-One($excel, $job, $res) {
    $src = $job.Src
    $pdf = $job.Pdf
    $wb  = $null
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('xl2pdf_' + [guid]::NewGuid().ToString('N') + [System.IO.Path]::GetExtension($src))

    try {
        Write-Log 'Opening workbook, please wait...'

        # Work on a temporary copy (plain ASCII name), so it does not matter if the original is open in Excel
        Copy-Item -LiteralPath $src -Destination $tmp -Force
        (Get-Item -LiteralPath $tmp).IsReadOnly = $false

        $wb    = $excel.Workbooks.Open($tmp, 0, $true)    # no link updates, read-only
        $info  = Get-SheetInfo $wb
        $names = $info.Names

        # ---- Which sheets? ($null = whole workbook) ----
        $selected = $null
        $note     = ''
        switch (Get-Code 'Sheets') {
            'ASK' {
                $c = Show-SheetPicker $job.Name $wb $info
                if ($c.Skip) { $res.Status = 'SKIP'; $res.Text = 'skipped by you'; return }
                $selected = $c.Selected
            }
            'SAME' {
                if ($UI.Shared) {
                    $r = Resolve-Selection $UI.Shared $names
                    if ($r.Errors.Count -gt 0) {
                        Write-Log ('Not found in this file: ' + ($r.Errors -join ' | ')) 'warn'
                        $note = '   (not found in this file: ' + ($r.Errors -join ' | ') + ')'
                    }
                    if ($r.Indexes.Count -eq 0) {
                        $res.Status = 'SKIP'
                        $res.Text   = 'none of the chosen sheets exist in this file'
                        return
                    }
                    $selected = $r.Indexes
                }
            }
            'ACTIVE' {
                $act = @(Get-ActiveSheetIndexes $wb)
                if ($act.Count -gt 0) {
                    $selected = $act
                    Write-Log ('Active sheet(s): ' + (($act | ForEach-Object { '{0}:{1}' -f $_, $names[$_ - 1] }) -join ',  '))
                }
            }
        }

        # ---- Sheets that get the page setup and the export ----
        $exportIdx = New-Object 'System.Collections.Generic.List[int]'
        if ($selected) {
            foreach ($n in $selected) {
                $sh = $wb.Sheets.Item($n)
                if ([int]$sh.Visible -ne -1) {
                    # Hidden sheet chosen on purpose: unhide it in the temporary copy only
                    try { $sh.Visible = -1 }
                    catch {
                        Write-Log ('Skipped (cannot unhide): ' + $names[$n - 1]) 'warn'
                        continue
                    }
                }
                $exportIdx.Add($n)
            }
            if ($exportIdx.Count -eq 0) { throw 'None of the chosen sheets can be exported.' }
        }
        else {
            for ($n = 1; $n -le $wb.Sheets.Count; $n++) { $exportIdx.Add($n) }
        }

        # ---- Page setup (empty = same as manual Export: leave the file's own settings alone) ----
        $vals = Get-PageSetupValues
        if ($vals.Count -eq 0) {
            Write-Log 'Page setup: kept as saved in the file (same as manual Export)'
        }
        else {
            Write-Log ('Page setup: ' + (Get-PageSetupText))
            # Zoom must be set first: FitToPagesWide / FitToPagesTall only count once Zoom is False
            $keys = @($vals.Keys | Sort-Object { if ($_ -eq 'Zoom') { 0 } else { 1 } })
            foreach ($n in $exportIdx) {
                $sh = $wb.Sheets.Item($n)
                $ps = $sh.PageSetup
                foreach ($k in $keys) {
                    try { $ps.$k = $vals[$k] }
                    catch { if ($SheetOnlyProps -notcontains $k) { throw } }
                }
                Release $ps
                $ps = $null
                $sh = $null
            }
        }

        # ---- Export ----
        # Arguments: Type = PDF (0), file, Quality = Standard (0), include document properties, do not ignore print areas
        # These are the same defaults as the manual Create PDF/XPS dialog
        if ($selected) {
            $label = ($exportIdx | ForEach-Object { '{0}:{1}' -f $_, $names[$_ - 1] }) -join ',  '
            Write-Log ('Exporting sheets: ' + $label)

            try { $wb.Activate() } catch {}
            $first = $true
            foreach ($n in $exportIdx) {
                $sh = $wb.Sheets.Item($n)
                [void]$sh.Select($first)        # first = replace selection, others = add to it
                $first = $false
                $sh = $null
            }
            $excel.ActiveSheet.ExportAsFixedFormat(0, $pdf, 0, $true, $false)     # exports all selected sheets
        }
        else {
            Write-Log 'Exporting whole workbook...'
            $wb.ExportAsFixedFormat(0, $pdf, 0, $true, $false)
        }

        Write-Log ('PDF exported to: ' + $pdf) 'ok'
        $res.Status = 'OK'
        $res.Text   = $job.Name + '   ->   ' + [System.IO.Path]::GetFileName($pdf) + $note
    }
    finally {
        # Close this workbook and release its handles
        $sh = $null
        $ps = $null
        if ($wb) { try { $wb.Close($false) } catch {} }
        Release $wb
        $wb = $null
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()

        # Remove the temporary copy (retry briefly in case Excel is still releasing it)
        for ($i = 0; $i -lt 10; $i++) {
            if (-not (Test-Path -LiteralPath $tmp)) { break }
            Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
            if (Test-Path -LiteralPath $tmp) { Start-Sleep -Milliseconds 300 }
        }
    }
}

# =====================================================================================
#  6. CONVERT ALL FILES IN THE LIST  (runs when "Convert to PDF" is pressed)
# =====================================================================================
function Start-Convert {
    if ($UI.Busy) { return }
    $paths = @($lst.Items | ForEach-Object { [string]$_ })
    if ($paths.Count -eq 0) { Show-Msg 'Add at least one Excel file first.'; return }

    $UI.Busy   = $true
    $UI.Shared = $null
    Update-Ui

    $okList   = New-Object 'System.Collections.Generic.List[string]'
    $failList = New-Object 'System.Collections.Generic.List[string]'
    $skipList = New-Object 'System.Collections.Generic.List[string]'
    $excel    = $null

    try {
        # ---- Build the job list (PDF goes next to each Excel file) ----
        $todo    = New-Object 'System.Collections.Generic.List[object]'
        $usedPdf = @{}
        foreach ($p in $paths) {
            $nm  = [System.IO.Path]::GetFileName($p)
            $ext = [System.IO.Path]::GetExtension($p).ToLowerInvariant()
            if (-not (Test-Path -LiteralPath $p -PathType Leaf)) {
                $skipList.Add($nm + '   (file no longer exists)')
                continue
            }
            # Same PDF name already used in this run (e.g. Book.xlsx and Book.xlsm): add the extension to the name
            $pdf = [System.IO.Path]::ChangeExtension($p, '.pdf')
            if ($usedPdf.ContainsKey($pdf.ToLowerInvariant())) {
                $pdf = Join-Path ([System.IO.Path]::GetDirectoryName($p)) ([System.IO.Path]::GetFileNameWithoutExtension($p) + '_' + $ext.TrimStart('.') + '.pdf')
            }
            $usedPdf[$pdf.ToLowerInvariant()] = $true
            $todo.Add([pscustomobject]@{ Src = $p; Pdf = $pdf; Name = $nm })
        }

        if ($todo.Count -eq 0) {
            Write-Log 'Nothing to convert.' 'warn'
            return
        }

        if ((Get-Code 'Sheets') -eq 'SAME') {
            if (-not (Read-SharedChoice)) { Write-Log 'Cancelled.' 'warn'; return }
        }

        Set-Progress 0 $todo.Count

        try {
            Write-Log 'Starting Excel...'

            # Separate, hidden Excel instance (does not touch the Excel you already have open)
            $excel = New-Object -ComObject Excel.Application
            $excel.DisplayAlerts      = $false
            $excel.EnableEvents       = $false
            $excel.AutomationSecurity = 3     # 3 = macros disabled silently, no security prompts (1 = run macros without prompts)

            $pos = 0
            foreach ($job in $todo) {
                $pos++
                Write-Log ''
                Write-Log ('[{0}/{1}]  {2}' -f $pos, $todo.Count, $job.Name) 'head'

                $res = @{ Status = 'FAIL'; Text = '' }
                try {
                    Convert-One $excel $job $res
                }
                catch {
                    $msg = $_.Exception.Message
                    Write-Log ('ERROR: ' + $msg) 'err'
                    $res.Status = 'FAIL'
                    $res.Text   = $msg
                }

                if ($res.Status -eq 'OK')        { $okList.Add($res.Text) }
                elseif ($res.Status -eq 'SKIP')  { Write-Log 'Skipped.' 'warn'; $skipList.Add($job.Name + '   (' + $res.Text + ')') }
                else                             { $failList.Add($job.Name + '   (' + $res.Text + ')') }

                Set-Progress $pos $todo.Count
            }
        }
        catch {
            Write-Log ('ERROR: ' + $_.Exception.Message) 'err'
            Write-Log '(Is Microsoft Excel installed on this PC?)' 'err'
            $failList.Add('Excel   (' + $_.Exception.Message + ')')
        }
        finally {
            # Quit Excel and release the handle
            if ($excel) { try { $excel.Quit() } catch {} }
            Release $excel
            $excel = $null
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            [GC]::Collect()
        }

        # ---- Summary ----
        Write-Log ''
        Write-Log ('Done:  {0} exported,  {1} failed,  {2} skipped' -f $okList.Count, $failList.Count, $skipList.Count) 'head'
        foreach ($m in $okList)   { Write-Log ('  OK       ' + $m) 'ok' }
        foreach ($m in $failList) { Write-Log ('  FAILED   ' + $m) 'err' }
        foreach ($m in $skipList) { Write-Log ('  SKIPPED  ' + $m) 'warn' }
        if ($failList.Count -gt 0) {
            Write-Log '(If a failure is a paper-size error: Excel needs a printer driver, e.g. Microsoft Print to PDF, to be installed.)' 'warn'
        }
        Write-Log ''
    }
    catch {
        Write-Log ('ERROR: ' + $_.Exception.Message) 'err'
        $failList.Add('(' + $_.Exception.Message + ')')
    }
    finally {
        $UI.Busy = $false
        Update-Ui
    }

    # Quick mode closes the window by itself when everything went fine
    if ($Quiet -and $failList.Count -eq 0 -and $skipList.Count -eq 0) { $form.Close() }
}

# =====================================================================================
#  7. BUILD AND SHOW THE WINDOW
#     Layout is done with docking and auto-sizing panels, so it follows the font and
#     the Windows display scaling instead of fixed pixel positions.
# =====================================================================================
try {
    Set-Console $false

    $form = New-Object System.Windows.Forms.Form
    $form.Text          = 'Excel to PDF'
    $form.AutoScaleMode = 'None'
    $form.Font          = $UIFont
    $form.BackColor     = $Pal.Bg
    $form.ForeColor     = $Pal.Text
    $form.StartPosition = 'CenterScreen'
    $form.ClientSize    = Sz 600 540
    $form.MinimumSize   = Sz 560 480
    $form.Padding       = New-Object System.Windows.Forms.Padding((Px 14))
    $form.AllowDrop     = $true
    $form.Add_HandleCreated({ Set-DarkTitle $this })

    $tip = New-Object System.Windows.Forms.ToolTip

    # ---- Log (fills the space that is left) ----
    $logWrap = New-Object System.Windows.Forms.Panel
    $logWrap.Dock      = 'Fill'
    $logWrap.BackColor = $Pal.Field
    $logWrap.Padding   = New-Object System.Windows.Forms.Padding((Px 10), (Px 8), (Px 6), (Px 8))

    $log = New-Object System.Windows.Forms.RichTextBox
    $log.Dock          = 'Fill'
    $log.BorderStyle   = 'None'
    $log.BackColor     = $Pal.Field
    $log.ForeColor     = $Pal.Text
    $log.Font          = $MonoFont
    $log.ReadOnly      = $true
    $log.ScrollBars    = 'Vertical'
    $log.HideSelection = $false
    $log.TabStop       = $false
    $log.Add_HandleCreated({ Set-DarkScroll $this })
    $logWrap.Controls.Add($log)

    # ---- Bottom bar: the one main button ----
    $bottom = New-Object System.Windows.Forms.FlowLayoutPanel
    $bottom.Dock          = 'Bottom'
    $bottom.FlowDirection = 'RightToLeft'
    $bottom.WrapContents  = $false
    $bottom.AutoSize      = $true
    $bottom.AutoSizeMode  = 'GrowAndShrink'
    $bottom.Padding       = New-Object System.Windows.Forms.Padding(0, (Px 10), 0, 0)

    $btnGo = New-Object System.Windows.Forms.Button
    $btnGo.Text      = 'Convert to PDF'
    $btnGo.Size      = New-Object System.Drawing.Size(((Get-TextWidth 'Convert to PDF') + (Px 32)), (Px 28))
    $btnGo.Margin    = New-Object System.Windows.Forms.Padding(0)
    $btnGo.FlatStyle = 'Flat'
    $btnGo.FlatAppearance.BorderSize = 0
    $btnGo.FlatAppearance.MouseOverBackColor = $Pal.AccentHi
    $btnGo.UseVisualStyleBackColor = $false
    $btnGo.BackColor = $Pal.Accent
    $btnGo.ForeColor = [System.Drawing.Color]::White
    $bottom.Controls.Add($btnGo)

    # ---- Thin progress line ----
    $progWrap = New-Object System.Windows.Forms.Panel
    $progWrap.Dock    = 'Top'
    $progWrap.Height  = Px 14
    $progWrap.Padding = New-Object System.Windows.Forms.Padding(0, (Px 5), 0, (Px 6))

    $barBack = New-Object System.Windows.Forms.Panel
    $barBack.Dock      = 'Fill'
    $barBack.BackColor = $Pal.Btn
    $barFill = New-Object System.Windows.Forms.Panel
    $barFill.Dock      = 'Left'
    $barFill.Width     = 0
    $barFill.BackColor = $Pal.Accent
    $barBack.Controls.Add($barFill)
    $progWrap.Controls.Add($barBack)

    # ---- Settings: one row per option (generated from the SETTINGS TABLE) ----
    $setPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $setPanel.Dock          = 'Top'
    $setPanel.FlowDirection = 'TopDown'
    $setPanel.WrapContents  = $false
    $setPanel.AutoSize      = $true
    $setPanel.AutoSizeMode  = 'GrowAndShrink'
    $setPanel.Padding       = New-Object System.Windows.Forms.Padding(0, 0, 0, (Px 4))

    $labW = 0
    foreach ($o in $Options) { $labW = [Math]::Max($labW, (Get-TextWidth $o.Label)) }
    $labW += (Px 14)

    $Ctl = @{}
    foreach ($o in $Options) {
        $row = New-Object System.Windows.Forms.FlowLayoutPanel
        $row.FlowDirection = 'LeftToRight'
        $row.WrapContents  = $false
        $row.AutoSize      = $true
        $row.AutoSizeMode  = 'GrowAndShrink'
        $row.Margin        = New-Object System.Windows.Forms.Padding(0)
        $row.Padding       = New-Object System.Windows.Forms.Padding(0)

        $lab = New-Object System.Windows.Forms.Label
        $lab.Text      = $o.Label
        $lab.AutoSize  = $false
        $lab.Size      = New-Object System.Drawing.Size($labW, (Px 24))
        $lab.Margin    = New-Object System.Windows.Forms.Padding(0, (Px 2), 0, (Px 2))
        $lab.TextAlign = 'MiddleLeft'
        $lab.ForeColor = $Pal.Muted
        $row.Controls.Add($lab)

        $btns = @()
        for ($k = 0; $k -lt $o.Items.Count; $k++) {
            $it = $o.Items[$k]
            $rb = New-Object System.Windows.Forms.RadioButton
            $rb.Appearance = 'Button'
            $rb.FlatStyle  = 'Flat'
            $rb.FlatAppearance.BorderSize         = 0
            $rb.FlatAppearance.CheckedBackColor   = $Pal.Accent
            $rb.FlatAppearance.MouseOverBackColor = $Pal.BtnHover
            $rb.UseVisualStyleBackColor = $false
            $rb.BackColor  = $Pal.Btn
            $rb.AutoSize   = $false
            $rb.UseMnemonic = $false
            $rb.Text       = [string]$it.S
            $rb.Size       = New-Object System.Drawing.Size(((Get-TextWidth ([string]$it.S)) + (Px 18)), (Px 24))
            $rb.Margin     = New-Object System.Windows.Forms.Padding(0, (Px 2), (Px 4), (Px 2))
            $rb.TextAlign  = 'MiddleCenter'
            $rb.TabStop    = $false
            $rb.Tag        = @{ Id = $o.Id; Idx = $k }
            [void]$tip.SetToolTip($rb, [string]$it.T)
            $row.Controls.Add($rb)
            $btns += $rb
        }
        # Tick the starting choice after all buttons are in the row, then start listening for clicks
        foreach ($rb in $btns) {
            $on = ($rb.Tag.Idx -eq $Cfg[$o.Id])
            $rb.Checked = $on
            if ($on) { $rb.ForeColor = [System.Drawing.Color]::White } else { $rb.ForeColor = $Pal.BtnText }
        }
        foreach ($rb in $btns) {
            $rb.Add_CheckedChanged({
                if ($this.Checked) {
                    $this.ForeColor = [System.Drawing.Color]::White
                    $Cfg[[string]$this.Tag.Id] = [int]$this.Tag.Idx
                    Update-Ui
                }
                else {
                    $this.ForeColor = $Pal.BtnText
                }
            })
        }

        $setPanel.Controls.Add($row)
        $Ctl[$o.Id] = @{ Row = $row; Buttons = $btns }
    }

    # ---- Files: header with small text buttons, then the list ----
    $filesPanel = New-Object System.Windows.Forms.Panel
    $filesPanel.Dock    = 'Top'
    $filesPanel.Height  = Px 104
    $filesPanel.Padding = New-Object System.Windows.Forms.Padding(0, 0, 0, (Px 10))

    $listWrap = New-Object System.Windows.Forms.Panel
    $listWrap.Dock      = 'Fill'
    $listWrap.BackColor = $Pal.Field
    $listWrap.Padding   = New-Object System.Windows.Forms.Padding((Px 10), (Px 6), (Px 6), (Px 6))

    $lst = New-Object System.Windows.Forms.ListBox
    $lst.Dock                = 'Fill'
    $lst.BorderStyle         = 'None'
    $lst.BackColor           = $Pal.Field
    $lst.ForeColor           = $Pal.Text
    $lst.IntegralHeight      = $false
    $lst.SelectionMode       = 'MultiExtended'
    $lst.HorizontalScrollBar = $true
    $lst.AllowDrop           = $true
    $lst.Add_HandleCreated({ Set-DarkScroll $this })
    $listWrap.Controls.Add($lst)

    $header = New-Object System.Windows.Forms.Panel
    $header.Dock   = 'Top'
    $header.Height = Px 24

    $lblFiles = New-Object System.Windows.Forms.Label
    $lblFiles.Dock      = 'Fill'
    $lblFiles.TextAlign = 'MiddleLeft'
    $lblFiles.ForeColor = $Pal.Muted

    $linkBar = New-Object System.Windows.Forms.FlowLayoutPanel
    $linkBar.Dock          = 'Right'
    $linkBar.FlowDirection = 'RightToLeft'
    $linkBar.WrapContents  = $false
    $linkBar.AutoSize      = $true
    $linkBar.AutoSizeMode  = 'GrowAndShrink'

    function New-LinkButton([string]$text) {
        $b = New-Object System.Windows.Forms.Button
        $b.Text      = $text
        $b.Size      = New-Object System.Drawing.Size(((Get-TextWidth $text) + (Px 16)), (Px 22))
        $b.Margin    = New-Object System.Windows.Forms.Padding(0)
        $b.FlatStyle = 'Flat'
        $b.FlatAppearance.BorderSize = 0
        $b.FlatAppearance.MouseOverBackColor = $Pal.BtnHover
        $b.UseVisualStyleBackColor = $false
        $b.BackColor = $Pal.Bg
        $b.ForeColor = $Pal.Text
        $b.TabStop   = $false
        return $b
    }
    $btnClear  = New-LinkButton 'Clear'
    $btnRemove = New-LinkButton 'Remove'
    $btnAdd    = New-LinkButton '+ Add'
    foreach ($b in @($btnClear, $btnRemove, $btnAdd)) { $linkBar.Controls.Add($b) }

    $header.Controls.Add($lblFiles)
    $header.Controls.Add($linkBar)
    $filesPanel.Controls.Add($listWrap)
    $filesPanel.Controls.Add($header)

    # ---- Put everything on the window (Fill first, the last Top added ends up highest) ----
    $form.Controls.Add($logWrap)
    $form.Controls.Add($bottom)
    $form.Controls.Add($progWrap)
    $form.Controls.Add($setPanel)
    $form.Controls.Add($filesPanel)

    # ---- Events ----
    $onEnter = { if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) { $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy } }
    $onDrop  = { Add-Files ($_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)) }
    $form.Add_DragEnter($onEnter)
    $form.Add_DragDrop($onDrop)
    $lst.Add_DragEnter($onEnter)
    $lst.Add_DragDrop($onDrop)

    $btnAdd.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title       = 'Choose Excel files'
        $dlg.Multiselect = $true
        $dlg.Filter      = 'Excel files|*.xls;*.xlsx;*.xlsm;*.xlsb;*.xltx;*.xltm;*.csv|All files|*.*'
        if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) { Add-Files $dlg.FileNames }
        $dlg.Dispose()
    })
    $btnRemove.Add_Click({
        $sel = @($lst.SelectedItems | ForEach-Object { $_ })
        foreach ($s in $sel) { $lst.Items.Remove($s) }
        Update-Ui
    })
    $btnClear.Add_Click({ $lst.Items.Clear(); Update-Ui })
    $btnGo.Add_Click({ Start-Convert })

    $form.Add_FormClosing({
        if ($UI.Busy) {
            $_.Cancel = $true
            Show-Msg 'A conversion is still running. Please wait until it has finished.'
        }
    })

    $form.Add_Shown({
        $form.Activate()
        if ($Quiet -and $lst.Items.Count -gt 0) { Start-Convert }
    })

    # ---- Start-up: quick-mode fallback, dropped files, first screen state ----
    if ($Quiet -and ((Get-Code 'Sheets') -in @('ASK', 'SAME'))) {
        # Quick mode cannot ask which sheets, so those two choices fall back to the whole workbook
        $Ctl['Sheets'].Buttons[0].Checked = $true
        Write-Log 'Quick mode cannot ask for sheets: using the entire workbook.' 'warn'
    }
    if ($Quiet) { Write-Log 'QUICK MODE: converting with the default settings, no questions.' 'head' }

    $initial = @()
    for ($f = 1; $f -le [int]$env:XL_COUNT; $f++) { $initial += [Environment]::GetEnvironmentVariable("XL_FILE_$f") }
    Update-Ui
    Add-Files $initial

    [void]$form.ShowDialog()
}
catch {
    Set-Console $true
    [void][System.Windows.Forms.MessageBox]::Show('Excel to PDF stopped with an error:' + "`r`n`r`n" + $_.Exception.Message, 'Excel to PDF', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    exit 1
}