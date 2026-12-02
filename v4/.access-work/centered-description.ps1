$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$front = Join-Path $root 'Maintenance Daily Reports.accdb'
$stage = Join-Path $PSScriptRoot 'centered-description-stage.accdb'
$hash = (Get-FileHash $front).Hash
Copy-Item $front $stage -Force
$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 1
    $app.OpenCurrentDatabase($stage, $true)
    $name = 'Report Grid Centered'
    $app.DoCmd.OpenForm($name, 1)
    $grid = $app.Forms.Item($name)
    $description = $grid.Controls.Item('colDescription')
    if ($description.ControlSource -ne 'Description') { throw 'Unexpected description binding' }
    $header = @($grid.Controls | Where-Object { $_.Section -eq 1 -and $_.Caption -like 'Description*' })[0]
    if (!$header) { throw 'Missing description header' }
    $header.Width = $header.Width - 2050
    $button = $app.CreateControl($name, 104, 1, '', '', ($header.Left + $header.Width + 30), 45, 1960, 350)
    $button.Name = 'cmdRowHeight'
    $button.Caption = 'Expand rows'
    $button.FontName = 'Tahoma'
    $button.FontSize = 9
    $button.OnClick = '[Event Procedure]'
    $button.ControlTipText = 'Switch between compact and expanded descriptions'
    $description.ScrollBars = 2
    $description.Top = 60
    $description.Height = 640
    $description.TopMargin = 30
    $description.BottomMargin = 30
    $description.ControlTipText = 'Click to scroll through a long description. Double-click to open the report.'
    $grid.Section(0).Height = 760
    $code = @'
Public Sub cmdRowHeight_Click()
    Dim rowHeight As Long
    If Me.Section(acDetail).Height < 1500 Then
        rowHeight = 2040
        Me.cmdRowHeight.Caption = "Compact rows"
    Else
        rowHeight = 760
        Me.cmdRowHeight.Caption = "Expand rows"
    End If
    If rowHeight > Me.Section(acDetail).Height Then Me.Section(acDetail).Height = rowHeight
    Me.colDescription.Height = rowHeight - 120
    Dim cell As Control
    For Each cell In Me.Section(acDetail).Controls
        If cell.Visible And cell.Name <> "colDescription" Then
            If cell.ControlType = acTextBox Or cell.ControlType = acCheckBox Then cell.Top = (rowHeight - cell.Height) \ 2
        End If
    Next
    Me.Section(acDetail).Height = rowHeight
End Sub
'@
    $grid.Module.InsertLines($grid.Module.CountOfLines + 1, ($code -replace '\r?\n', "`r`n"))
    $app.DoCmd.Close(2,$name,1)
    $app.CloseCurrentDatabase()
    $test = Join-Path $PSScriptRoot 'centered-description-test.accdb'
    Copy-Item $stage $test -Force
    $app.Quit(2)
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 1
    $app.OpenCurrentDatabase($test, $true)
    $db = $app.CurrentDb()
    foreach ($table in $db.TableDefs) {
        if ($table.Connect -like '*DATABASE=*') {
            $table.Connect = ';DATABASE=' + (Join-Path $root 'Maintenance Data.accdb')
            $table.RefreshLink()
        }
    }
    $app.LoadFromText(5,'TestGridNavigation',(Join-Path $PSScriptRoot 'reports-grid-verify.bas'))
    $testModule = Join-Path $PSScriptRoot 'centered-description-test-win.bas'
    [IO.File]::WriteAllText($testModule, ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'centered-description-test.bas')) -replace '\r?\n', "`r`n"), [Text.Encoding]::ASCII)
    $app.LoadFromText(5,'TestGridHeight',$testModule)
    $app.DoCmd.OpenForm('Reports')
    "Test database trusted: $($app.CurrentProject.IsTrusted); modules: $($app.CurrentProject.AllModules.Count)"
    if ($app.Run('VerifyRowHeights') -ne 'PASS') { throw 'Height verification failed' }
    if ($app.Eval('VerifyStyledReports()') -ne 'PASS') { throw 'Grid navigation verification failed' }
    'Passed: compact/expanded geometry, multiline text, empty results, view switching and filters.'
    $app.CloseCurrentDatabase()
} finally { $app.Quit(2) }
if (Test-Path ([IO.Path]::ChangeExtension($front, 'laccdb'))) { throw 'Close the report database before installation.' }
if ((Get-FileHash $front).Hash -ne $hash) { throw 'Database changed; rebuild first.' }
$backup = Join-Path $PSScriptRoot ('Before centered descriptions ' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.accdb')
[IO.File]::Replace($stage, $front, $backup)
"Installed. Backup: $backup"
