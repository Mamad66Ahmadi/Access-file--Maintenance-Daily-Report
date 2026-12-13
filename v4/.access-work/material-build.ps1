param([switch]$Install)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$work = Join-Path $PSScriptRoot 'material-work'
$front = Join-Path $root 'Maintenance Daily Reports.accdb'
$back = Join-Path $root 'Maintenance Data.accdb'
$frontStage = Join-Path $work 'material-front.accdb'
$backStage = Join-Path $work 'material-data.accdb'
$testData = Join-Path $work 'material-test-data.accdb'
$verified = Join-Path $work 'verified.json'

function CheckClosed($path) {
    if (Test-Path ([IO.Path]::ChangeExtension($path, 'laccdb'))) { throw "Close $path and try again." }
    $file = [IO.File]::Open($path, 'Open', 'ReadWrite', 'None')
    $file.Dispose()
}

function SetLinks($db, $path) {
    foreach ($table in $db.TableDefs) {
        if ($table.Connect.StartsWith(';DATABASE=')) {
            $table.Connect = ';DATABASE=' + $path
            $table.RefreshLink()
        }
    }
}

function CountRows($db, $where = '') {
    $rows = $db.OpenRecordset("SELECT Count(*) AS Total FROM DailyReports $where", 4)
    try { [int]$rows.Fields.Item(0).Value } finally { $rows.Close() }
}

if ($Install) {
    $manifest = Get-Content -Raw $verified | ConvertFrom-Json
    CheckClosed $front
    CheckClosed $back
    if ((Get-FileHash $front).Hash -ne $manifest.Front -or (Get-FileHash $back).Hash -ne $manifest.Back) {
        throw 'The original files changed during verification. Rebuild from fresh copies.'
    }
    if ((Get-FileHash $frontStage).Hash -ne $manifest.FrontStage -or (Get-FileHash $backStage).Hash -ne $manifest.BackStage) {
        throw 'The verified copies changed before installation.'
    }
    $stamp = Get-Date -Format yyyyMMdd-HHmmss
    $backBackup = Join-Path $PSScriptRoot "Maintenance Data - before material $stamp.accdb"
    $frontBackup = Join-Path $PSScriptRoot "Maintenance Daily Reports - before material $stamp.accdb"
    $nextBack = Join-Path $work 'install-data.accdb'
    $nextFront = Join-Path $work 'install-front.accdb'
    Copy-Item -LiteralPath $backStage -Destination $nextBack -Force
    Copy-Item -LiteralPath $frontStage -Destination $nextFront -Force
    [IO.File]::Replace($nextBack, $back, $backBackup)
    try {
        $engineApp = New-Object -ComObject Access.Application
        try {
            $db = $engineApp.DBEngine.OpenDatabase($nextFront, $true)
            try {
                SetLinks $db $back
                $table = $db.TableDefs.Item('DailyReports')
                if ($table.Fields.Item('NeedsMaterial').Type -ne 1 -or $table.Fields.Item('Material').Type -ne 10 -or (CountRows $db) -ne $manifest.Rows) {
                    throw 'The installed backend link did not return the expected schema and rows.'
                }
            } finally { $db.Close() }
        } finally { $engineApp.Quit(2) }
        CheckClosed $front
        if ((Get-FileHash $front).Hash -ne $manifest.Front) { throw 'The front end changed before replacement.' }
        [IO.File]::Replace($nextFront, $front, $frontBackup)
    } catch {
        $failedBack = Join-Path $work "material-data-rollback-$stamp.accdb"
        [IO.File]::Replace($backBackup, $back, $failedBack)
        throw
    }
    "Installed both files. Existing reports preserved: $($manifest.Rows)."
    "Backups: $frontBackup ; $backBackup"
    return
}

$originalFront = (Get-FileHash $front).Hash
$originalBack = (Get-FileHash $back).Hash
Copy-Item -LiteralPath $front -Destination $frontStage -Force
Copy-Item -LiteralPath $back -Destination $backStage -Force
if ((Get-FileHash $frontStage).Hash -ne $originalFront -or (Get-FileHash $backStage).Hash -ne $originalBack) {
    throw 'The original files changed while copying.'
}
$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 1
    $data = $app.DBEngine.OpenDatabase($backStage, $true)
    try {
        $existing = CountRows $data
        $data.Execute('ALTER TABLE DailyReports ADD COLUMN Material TEXT(255)', 128)
        $data.Execute('ALTER TABLE DailyReports ADD COLUMN NeedsMaterial BIT', 128)
        $table = $data.TableDefs.Item('DailyReports')
        if ($table.ValidationRule) { throw 'An existing table validation rule must be preserved.' }
        $table.Fields.Item('NeedsMaterial').DefaultValue = 'True'
        $table.ValidationRule = '([NeedsMaterial]=False) Or (Len(Trim([Material] & ""))>0)'
        $table.ValidationText = 'Enter the material needed, or uncheck Needs material.'
        if ((CountRows $data 'WHERE NeedsMaterial=False AND Material IS NULL') -ne $existing) {
            throw 'Existing report values did not migrate as expected.'
        }
        "Backend schema verified on $existing existing reports."
    } finally { $data.Close() }
    Copy-Item -LiteralPath $backStage -Destination $testData -Force

    $app.OpenCurrentDatabase($frontStage, $true)
    $db = $app.CurrentDb()
    SetLinks $db $testData
    $query = $db.QueryDefs.Item('qryDailyReportGrid')
    $query.SQL = $query.SQL.Replace('R.PermitNumber', 'R.PermitNumber, R.Material, R.NeedsMaterial')
    $query.Close()
    foreach ($name in 'Report Entry', 'Report Grid', 'Reports') {
        $app.LoadFromText(2, $name, (Join-Path $work "new-$name.form.txt"))
        "Loaded form: $name"
    }
    $app.LoadFromText(3, 'Daily Reports Print', (Join-Path $work 'new-Daily Reports Print.report.txt'))
    $app.LoadFromText(5, 'VerifyMaterialBuild', (Join-Path $PSScriptRoot 'material-verify.bas'))
    $result = $app.Eval('VerifyMaterial()')
    if ($result -notlike 'OK:*') { throw $result }
    $result
    $app.DoCmd.DeleteObject(5, 'VerifyMaterialBuild')
    SetLinks $db $backStage
    $db.Close()
    $app.CloseCurrentDatabase()
} finally { $app.Quit(2) }
@{
    Front = $originalFront
    Back = $originalBack
    FrontStage = (Get-FileHash $frontStage).Hash
    BackStage = (Get-FileHash $backStage).Hash
    Rows = $existing
} | ConvertTo-Json | Set-Content -LiteralPath $verified -Encoding ASCII
