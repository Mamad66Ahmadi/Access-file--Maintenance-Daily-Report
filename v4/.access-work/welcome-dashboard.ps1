param([switch]$Install)

$ErrorActionPreference = 'Stop'
$front = Join-Path (Split-Path $PSScriptRoot) 'Maintenance Daily Reports.accdb'
$stage = Join-Path $PSScriptRoot 'welcome-dashboard-stage.accdb'
$manifest = Join-Path $PSScriptRoot 'welcome-dashboard.sha256'
if ($Install) {
    if (Test-Path ([IO.Path]::ChangeExtension($front, 'laccdb'))) { throw 'Close the front end before installing.' }
    $hashes = Get-Content -LiteralPath $manifest
    if ((Get-FileHash $front).Hash -ne $hashes[0] -or (Get-FileHash $stage).Hash -ne $hashes[1]) {
        throw 'The original or verified copy changed; rebuild before installing.'
    }
    $backup = Join-Path $PSScriptRoot ('Before welcome dashboard ' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.accdb')
    [IO.File]::Replace($stage, $front, $backup)
    "Installed. Backup: $backup"
    return
}

$sourceHash = (Get-FileHash $front).Hash
Copy-Item -LiteralPath $front -Destination $stage -Force
if ((Get-FileHash $stage).Hash -ne $sourceHash) { throw 'The front end changed while copying.' }

$windowSql = @'
SELECT DepartmentID, Count(*) AS ReportCount
FROM DailyReports
WHERE created_at >= DateAdd("h", -24, Now()) AND created_at <= Now()
GROUP BY DepartmentID;
'@
$dashboardSql = @'
SELECT D.DepartmentName, Nz(R.ReportCount, 0) AS Reports24h
FROM Departments AS D LEFT JOIN qryWelcomeRecentReportCounts AS R ON D.DepartmentID = R.DepartmentID
ORDER BY D.DepartmentName, D.DepartmentID;
'@

function Color($red, $green, $blue) { $red + 256 * $green + 65536 * $blue }
$navy = Color 24 46 65
$teal = Color 0 92 88
$slate = Color 68 88 103
$white = Color 255 255 255
$paper = Color 242 247 249
$line = Color 207 222 230

function AddLabel($formName, $name, $caption, $left, $top, $width, $height, $size, $foreground, $bold = $false, $align = 1) {
    $label = $app.CreateControl($formName, 100, 0, '', '', $left, $top, $width, $height)
    $label.Name = $name
    $label.Caption = $caption
    $label.FontName = 'Segoe UI'
    $label.FontSize = $size
    $label.FontBold = $bold
    $label.ForeColor = $foreground
    $label.BackStyle = 0
    $label.TextAlign = $align
}

function AddField($formName, $field, $left, $width, $foreground, $bold = $false, $align = 1) {
    $box = $app.CreateControl($formName, 109, 0, '', '', $left, 10, $width, 335)
    $box.Name = 'txt' + $field
    $box.ControlSource = $field
    $box.FontName = 'Segoe UI'
    $box.FontSize = 11
    $box.FontBold = $bold
    $box.ForeColor = $foreground
    $box.BackStyle = 0
    $box.BorderStyle = 0
    $box.SpecialEffect = 0
    $box.TextAlign = $align
    $box.Locked = $true
    $box.TabStop = $false
}

$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 3
    $app.OpenCurrentDatabase($stage, $true)
    $db = $app.CurrentDb()
    $null = $db.CreateQueryDef('qryWelcomeRecentReportCounts', $windowSql)
    $null = $db.CreateQueryDef('qryWelcomeDepartmentDashboard', $dashboardSql)

    $sub = $app.CreateForm()
    $temporaryName = $sub.Name
    $sub.DefaultView = 1
    $sub.RecordSource = 'qryWelcomeDepartmentDashboard'
    $sub.AllowAdditions = $false
    $sub.AllowDeletions = $false
    $sub.AllowEdits = $false
    $sub.RecordSelectors = $false
    $sub.NavigationButtons = $false
    $sub.DividingLines = $false
    $sub.ScrollBars = 2
    $sub.Width = 13020
    $sub.Section(0).Height = 360
    $sub.Section(0).BackColor = $white
    $sub.Section(0).AlternateBackColor = $paper
    AddField $temporaryName DepartmentName 245 9600 $navy
    AddField $temporaryName Reports24h 10700 1965 $teal $true 3
    $app.DoCmd.Close(2, $temporaryName, 1)
    $app.DoCmd.Rename('Welcome Department Dashboard', 2, $temporaryName)

    $name = $db.Properties.Item('StartupForm').Value
    $app.DoCmd.OpenForm($name, 1)
    $form = $app.Forms.Item($name)
    $panel = $app.CreateControl($name, 101, 0, '', '', 720, 4830, 13620, 3510)
    $panel.Name = 'boxDashboard'
    $panel.BackStyle = 1
    $panel.BackColor = $paper
    $panel.BorderColor = $line
    $panel.SpecialEffect = 0
    AddLabel $name lblDashboardTitle 'Reports submitted in the last 24 hours' 1020 4920 12800 435 16 $navy $true
    AddLabel $name lblDashboardDepartment 'DEPARTMENT' 1265 5430 9500 265 9 $slate $true
    AddLabel $name lblDashboardCount 'REPORTS' 11720 5430 1965 265 9 $slate $true 3
    $table = $app.CreateControl($name, 112, 0, '', '', 1020, 5730, 13020, 2535)
    $table.Name = 'subWelcomeDepartmentDashboard'
    $table.SourceObject = 'Form.Welcome Department Dashboard'
    $table.LinkMasterFields = ''
    $table.LinkChildFields = ''
    $table.BorderStyle = 0
    $table.TabStop = $false
    $form.ScrollBars = 3
    $app.DoCmd.Close(2, $name, 1)
    'Saved the Welcome dashboard.'
    $app.DoCmd.OpenForm($name)
    $form = $app.Forms.Item($name)
    if ($form.Command7.OnClick -ne '[Embedded Macro]') {
        throw 'Welcome navigation was not preserved.'
    }
    $db = $app.CurrentDb()
    $expected = $db.OpenRecordset('SELECT DepartmentID, DepartmentName FROM Departments ORDER BY DepartmentName, DepartmentID', 4)
    $rows = $form.Controls.Item('subWelcomeDepartmentDashboard').Form.RecordsetClone
    $checked = 0
    while (!$expected.EOF) {
        $id = $expected.Fields.Item('DepartmentID').Value
        $count = $db.OpenRecordset("SELECT Count(*) AS Total FROM DailyReports WHERE DepartmentID=$id AND created_at BETWEEN Now()-1 AND Now()", 4)
        $department = $expected.Fields.Item('DepartmentName').Value
        $total = $count.Fields.Item('Total').Value
        if ($rows.EOF -or $rows.Fields.Item('DepartmentName').Value -cne $department -or $rows.Fields.Item('Reports24h').Value -ne $total) {
            throw "Dashboard count mismatch for $department."
        }
        "${department}: $total"
        $count.Close()
        $expected.MoveNext()
        $rows.MoveNext()
        $checked++
    }
    if (!$rows.EOF -or $checked -eq 0) { throw 'Unexpected department rows.' }
    $expected.Close()
    $rows.Close()
    $app.DoCmd.Close(2, $name, 2)
    $app.CloseCurrentDatabase()
} finally {
    $app.Quit(2)
    $table = $panel = $form = $sub = $rows = $expected = $count = $db = $app = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$sourceHash, (Get-FileHash $stage).Hash | Set-Content -LiteralPath $manifest -Encoding ASCII
"Verified $checked departments in the running Welcome form."
