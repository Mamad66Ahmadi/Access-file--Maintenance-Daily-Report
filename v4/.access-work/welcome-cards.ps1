param([switch]$Install)

$ErrorActionPreference = 'Stop'
$front = Join-Path (Split-Path $PSScriptRoot) 'Maintenance Daily Reports.accdb'
$stage = Join-Path $PSScriptRoot 'welcome-restored-ready.accdb'
$manifest = Join-Path $PSScriptRoot 'welcome-restored.sha256'
$previousWelcome = Join-Path $PSScriptRoot 'welcome-dashboard-original.form.txt'
if ($Install) {
    if (Test-Path ([IO.Path]::ChangeExtension($front, 'laccdb'))) { throw 'Close the front end before installing.' }
    $hashes = Get-Content -LiteralPath $manifest
    if ((Get-FileHash $front).Hash -ne $hashes[0] -or (Get-FileHash $stage).Hash -ne $hashes[1]) {
        throw 'The original or verified copy changed; rebuild before installing.'
    }
    $backup = Join-Path $PSScriptRoot ('Before welcome restoration ' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.accdb')
    [IO.File]::Replace($stage, $front, $backup)
    "Installed. Backup: $backup"
    return
}

$source = [IO.File]::Open($front, 'Open', 'Read', 'ReadWrite')
try {
    $target = [IO.File]::Create($stage)
    try { $source.CopyTo($target) } finally { $target.Dispose() }
} finally { $source.Dispose() }
$sourceHash = (Get-FileHash $stage).Hash

function Color([string]$hex) {
    [Convert]::ToInt32(($hex.Substring(4,2) + $hex.Substring(2,2) + $hex.Substring(0,2)), 16)
}
$ink = Color '172B3B'
$white = Color 'FFFFFF'
$muted = Color '536777'
$outline = Color 'D5E1E8'
$accent = Color '177872'
$countColor = Color '0D605B'

function Shape($controlName, $left, $top, $width, $height, $fill, $border = $fill) {
    $shape = $app.CreateControl($name, 101, 0, '', '', $left, $top, $width, $height)
    $shape.Name = $controlName
    $shape.SpecialEffect = 0
    $shape.BackStyle = 1
    $shape.BackColor = $fill
    $shape.BorderColor = $border
}

function TextControl($controlName, $caption, $left, $top, $width, $height, $size, $color, $bold = $false) {
    $type = if ($caption.StartsWith('=')) { 109 } else { 100 }
    $item = $app.CreateControl($name, $type, 0, '', '', $left, $top, $width, $height)
    $item.Name = $controlName
    $item.FontName = 'Segoe UI'
    $item.FontSize = $size
    $item.FontBold = $bold
    $item.ForeColor = $color
    $item.BackStyle = 0
    $item.TextAlign = 1
    if ($type -eq 109) {
        $item.ControlSource = $caption
        $item.BorderStyle = 0
        $item.SpecialEffect = 0
        $item.Locked = $true
        $item.TabStop = $false
    } else {
        $item.Caption = $caption
    }
}

function WelcomeLayout($page) {
    "$($page.Width)|$($page.Section(0).Height)|$($page.Picture)|$($page.PictureType)|$($page.PictureSizeMode)|$($page.Caption)|$($page.PopUp)|$($page.Modal)"
    foreach ($controlName in 'Command7', 'Image10', 'Label14', 'Label15') {
        $control = $page.Controls.Item($controlName)
        "$controlName|$($control.Left)|$($control.Top)|$($control.Width)|$($control.Height)|$($control.Caption)|$($control.Picture)|$($control.OnClick)"
    }
}

$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 3
    $app.OpenCurrentDatabase($stage, $true)
    $db = $app.CurrentDb()
    $rows = $db.OpenRecordset('SELECT DepartmentID, DepartmentName FROM Departments ORDER BY DepartmentName, DepartmentID', 4)
    $departments = @(while (!$rows.EOF) {
        [pscustomobject]@{
            ID = [int]$rows.Fields.Item('DepartmentID').Value
            Name = [string]$rows.Fields.Item('DepartmentName').Value
        }
        $rows.MoveNext()
    })
    $rows.Close()
    if ($departments.Count -eq 0) { throw 'No departments are available.' }

    $name = $db.Properties.Item('StartupForm').Value
    if ($app.CurrentProject.AllForms.Item($name).IsLoaded) { $app.DoCmd.Close(2, $name, 2) }
    $app.DoCmd.DeleteObject(2, $name)
    $app.LoadFromText(2, $name, $previousWelcome)
    $db.Properties.Item('StartupForm').Value = $name
    $app.DoCmd.OpenForm($name, 1)
    $form = $app.Forms.Item($name)
    $originalLayout = @(WelcomeLayout $form)
    $panelLeft = 720
    $panelWidth = 13620
    $panelBottom = 8340
    $firstRowTop = 5420
    Shape boxDashboard $panelLeft 4830 $panelWidth 3510 (Color 'F2F7F9') $outline
    TextControl lblDashboardTitle 'Reports submitted in the last 24 hours' 1020 4920 12800 435 16 $ink $true
    $remainingControls = $form.Controls.Count
    $cardWidth = 3040
    $cardHeight = 1290
    $gap = 180
    for ($index = 0; $index -lt $departments.Count; $index++) {
        $row = [Math]::Floor($index / 4)
        $itemsInRow = [Math]::Min(4, $departments.Count - 4 * $row)
        $rowWidth = $itemsInRow * ($cardWidth + $gap) - $gap
        $left = $panelLeft + [int][Math]::Floor(($panelWidth - $rowWidth) / 2) + ($index % 4) * ($cardWidth + $gap)
        $top = $firstRowTop + $row * ($cardHeight + $gap)
        if ($top + $cardHeight -gt $panelBottom) { throw 'The cards do not fit inside the original dashboard area.' }
        $id = $departments[$index].ID
        Shape "boxDepartment$id" $left $top $cardWidth $cardHeight $white $outline
        Shape "barDepartment$id" ($left + 30) ($top + 160) 45 970 $accent
        TextControl "txtDepartment$id" ('=DLookUp("DepartmentName","Departments","DepartmentID={0}")' -f $id) ($left + 240) ($top + 115) 2475 330 11 $ink $true
        TextControl "txtCount$id" ('=Nz(DLookUp("ReportCount","qryWelcomeRecentReportCounts","DepartmentID={0}"),0)' -f $id) ($left + 235) ($top + 430) 2475 550 24 $countColor $true
        TextControl "lblUnits$id" 'REPORTS' ($left + 255) ($top + 1030) 1950 230 8 $muted $true
    }
    if (Compare-Object $originalLayout @(WelcomeLayout $form)) { throw 'A control outside the dashboard changed.' }
    $app.DoCmd.Close(2, $name, 1)
    'Restored the Welcome layout and saved the cards.'

    $app.DoCmd.OpenForm($name)
    $form = $app.Forms.Item($name)
    if ($form.Command7.OnClick -ne '[Embedded Macro]' -or $form.Controls.Count -ne $remainingControls + 5 * $departments.Count) {
        throw 'Unexpected controls or navigation in the saved Welcome form.'
    }
    foreach ($department in $departments) {
        $id = $department.ID
        $count = $db.OpenRecordset("SELECT Count(*) AS Total FROM DailyReports WHERE DepartmentID=$id AND created_at BETWEEN Now()-1 AND Now()", 4)
        $total = $count.Fields.Item('Total').Value
        $count.Close()
        if ($app.Eval("Forms![$name]!txtDepartment$id") -cne $department.Name -or $app.Eval("Forms![$name]!txtCount$id") -ne $total) {
            throw "Card mismatch for $($department.Name)."
        }
        "$($department.Name): $total"
    }
    Add-Type -AssemblyName System.Drawing
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class DashboardPreview {
    [StructLayout(LayoutKind.Sequential)] public struct Rect { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr window, out Rect bounds);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr window, int command);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr window, IntPtr dc, uint flags);
}
'@
    $null = [DashboardPreview]::ShowWindow([IntPtr][long]$app.hWndAccessApp(), 3)
    $window = [IntPtr][long]$form.hWnd
    $bounds = New-Object DashboardPreview+Rect
    if (![DashboardPreview]::GetWindowRect($window, [ref]$bounds)) { throw 'The Welcome window could not be measured.' }
    $bitmap = New-Object Drawing.Bitmap(($bounds.Right - $bounds.Left), ($bounds.Bottom - $bounds.Top))
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    $dc = $graphics.GetHdc()
    try { $captured = [DashboardPreview]::PrintWindow($window, $dc, 2) }
    finally { $graphics.ReleaseHdc($dc); $graphics.Dispose() }
    try {
        if (!$captured) { throw 'The Welcome window could not be captured.' }
        $bitmap.Save((Join-Path $PSScriptRoot 'welcome-restored-preview.png'), [Drawing.Imaging.ImageFormat]::Png)
    } finally { $bitmap.Dispose() }
    $app.DoCmd.Close(2, $name, 2)
    $app.CloseCurrentDatabase()
} finally {
    $app.Quit(2)
    $form = $rows = $count = $db = $app = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$sourceHash, (Get-FileHash $stage).Hash | Set-Content -LiteralPath $manifest -Encoding ASCII
"Verified $($departments.Count) cards in the running Welcome form."
