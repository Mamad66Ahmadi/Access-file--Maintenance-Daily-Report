param([switch]$Inspect)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$front=Join-Path $root 'Maintenance Daily Reports.accdb'
$stage=Join-Path $PSScriptRoot 'reports-responsive.accdb'
$hash=(Get-FileHash $front).Hash
Copy-Item $front $stage -Force
$app=New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity=1
    $app.OpenCurrentDatabase($stage,$true)
    $path=Join-Path $PSScriptRoot 'reports-responsive-form.txt'
    $app.SaveAsText(2,'Reports',$path)
    if ($Inspect) { return }
    $welcome=Join-Path $PSScriptRoot 'responsive-welcome-check.txt'
    $app.SaveAsText(2,'welcome',$welcome)
    $welcomeHash=(Get-FileHash $welcome).Hash
    $body=[IO.File]::ReadAllText($path)
    if (!$body.Contains('SourceObject ="Form.Report Grid Centered"')) { throw 'Unexpected restored Reports form.' }
    $body=$body.Replace('SourceObject ="Form.Report Grid Centered"','SourceObject ="Form.Report Grid"').Replace('    ScrollBars =0','    ScrollBars =3')
    $body=[regex]::Replace($body,'(?ms)^                Begin CommandButton\r?\n(?:(?!^                End\r?$).)*?^                    Name ="cmdGridView".*?^                End\r?\n','')
    $body=[regex]::Replace($body,'(?ms)^Public Sub cmdGridView_Click\(\).*?^End Sub\r?\n','')
    $flow=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'reports-flow.bas')) -replace '\r?\n',"`r`n"
    $body=[regex]::Replace($body,'(?ms)^Private Sub FitHeaderRTL\(\).*?^End Sub',$flow)
    $body=$body.Replace('    RecentDays 30', "    Me.subReports.Form.RowHeight = 660`r`n    RecentDays 30")
    $body=$body.Replace('Private Sub Form_Timer()', "Private Sub Form_Timer()`r`n    FitHeaderRTL")
    $body=$body -replace '(?m)^\s*HorizontalAnchor =1\r?\n',''
    if ($body.Contains('cmdGridView') -or !$body.Contains('Private Sub PlaceTool')) { throw 'Layout change incomplete.' }
    [IO.File]::WriteAllText($path,$body,[Text.Encoding]::Unicode)
    $app.LoadFromText(2,'Reports',$path)
    $app.DoCmd.OpenForm('Reports',1)
    foreach ($id in 'filtersPanel','Box47','Box58') {
        $control=$app.Forms.Item('Reports').Controls.Item($id)
        $control.Visible=$false
        $control.Move(0,0,60,60)
    }
    $app.DoCmd.Close(2,'Reports',1)
    $app.DoCmd.DeleteObject(2,'Report Grid Centered')
    $app.SaveAsText(2,'welcome',$welcome)
    if ((Get-FileHash $welcome).Hash -ne $welcomeHash) { throw 'Welcome definition changed.' }
    $app.CloseCurrentDatabase()
    $test=Join-Path $PSScriptRoot 'reports-responsive-test.accdb'
    Copy-Item $stage $test -Force
    $app.Quit(2)
    $app=New-Object -ComObject Access.Application
    $app.AutomationSecurity=1
    $app.Visible=$true
    $app.OpenCurrentDatabase($test,$true)
    $app.DoCmd.Close(2,'welcome',2)
    foreach ($table in $app.CurrentDb().TableDefs) {
        if ($table.Connect -like '*DATABASE=*') {
            $table.Connect=';DATABASE='+(Join-Path $root 'Maintenance Data.accdb')
            $table.RefreshLink()
        }
    }
    Add-Type 'using System; using System.Runtime.InteropServices; public class ReportWindow { [DllImport("user32")] public static extern bool ShowWindow(IntPtr hwnd,int state); [DllImport("user32")] public static extern bool MoveWindow(IntPtr hwnd,int x,int y,int width,int height,bool repaint); }'
    $handle=[IntPtr][long]$app.hWndAccessApp()
    foreach ($size in @(@(800,600),@(1024,768),@(1366,768),@(0,0),@(800,600))) {
        if ($size[0]) {
            $null=[ReportWindow]::ShowWindow($handle,9)
            $null=[ReportWindow]::MoveWindow($handle,0,0,$size[0],$size[1],$true)
        } else { $null=[ReportWindow]::ShowWindow($handle,3) }
        if (!$app.CurrentProject.AllForms.Item('Reports').IsLoaded) { $app.DoCmd.OpenForm('Reports') }
        Start-Sleep -Milliseconds 650
        $width=$app.Eval('Forms!Reports.InsideWidth')
        $rects=@()
        foreach ($id in @('lblTitle','lblSubtitle','cmdAdd','lblSearch','txtSearch','lblFrom','txtFrom','lblTo','txtTo','lblDepartment','cboDepartment','cmdFilter','cmdClear','cmdToday','cmdRefresh','lblCount','cmdExportExcel','cmdPrintReports','subReports','cmdLastTwo','cmdLastSeven','lblRows','cboPageSize','cmdFirst','cmdPrevious','lblPage','cmdNext','cmdLast','cmdDescending','cmdAscending','cboSort','lblSort','lblPriority','cboPriority','lblProgress','txtProgressFilter','lblActionList','cboActionList','Text56','Label57')) {
            $p="Forms!Reports!$id"
            if (!$app.Eval("$p.Visible")) { continue }
            $left=$app.Eval("$p.Left"); $top=$app.Eval("$p.Top")
            $right=$left+$app.Eval("$p.Width"); $bottom=$top+$app.Eval("$p.Height")
            if ($left -lt 0 -or $right -gt $width) { throw "$id outside width $width ($left - $right) at $size" }
            foreach ($prev in $rects) { if ($left -lt $prev.R -and $prev.L -lt $right -and $top -lt $prev.B -and $prev.T -lt $bottom) { throw "$id overlaps $($prev.Name) at $size" } }
            $rects+=@{L=$left;R=$right;T=$top;B=$bottom;Name=$id}
        }
        if ($app.Eval('Forms!Reports!subReports.Form.Name') -ne 'Report Grid') { throw 'Incorrect grid.' }
        "Verified $size ; Access content width $width"
    }
    $app.CloseCurrentDatabase()
} finally { $app.Quit(2) }
if ((Test-Path ([IO.Path]::ChangeExtension($front,'laccdb'))) -or (Get-FileHash $front).Hash -ne $hash) { throw 'Original open or changed.' }
$backup=Join-Path $PSScriptRoot ('Before responsive Reports '+(Get-Date -Format 'yyyyMMdd-HHmmss')+'.accdb')
[IO.File]::Replace($stage,$front,$backup)
"Installed. Backup: $backup"
