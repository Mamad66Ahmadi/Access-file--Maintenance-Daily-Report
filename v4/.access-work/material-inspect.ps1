$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$work = Join-Path $PSScriptRoot 'material-work'
New-Item -ItemType Directory -Force $work | Out-Null
$scan = Join-Path $work 'inspect.accdb'
$front = Join-Path $root 'Maintenance Daily Reports.accdb'
$back = Join-Path $root 'Maintenance Data.accdb'
Copy-Item -LiteralPath $front -Destination $scan -Force
$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 3
    $app.OpenCurrentDatabase($scan, $true)
    $db = $app.CurrentDb()
    foreach ($table in $db.TableDefs) {
        if ($table.Name -notlike 'MSys*') { "Table $($table.Name): $($table.SourceTableName) $($table.Connect)"; $table.Fields | ForEach-Object { "  $($_.Name):$($_.Type)" } }
    }
    foreach ($query in $db.QueryDefs) { "$($query.Name): $($query.SQL)" }
    foreach ($form in $app.CurrentProject.AllForms) {
        "Form $($form.Name)"
        $app.SaveAsText(2, $form.Name, (Join-Path $work ($form.Name + '.form.txt')))
    }
    foreach ($report in $app.CurrentProject.AllReports) {
        "Report $($report.Name)"
        $app.SaveAsText(3, $report.Name, (Join-Path $work ($report.Name + '.report.txt')))
    }
    foreach ($module in $app.CurrentProject.AllModules) {
        $app.SaveAsText(5, $module.Name, (Join-Path $work ($module.Name + '.bas')))
    }
    $data = $app.DBEngine.OpenDatabase($back, $false, $true)
    $table = $data.TableDefs.Item('DailyReports')
    "DailyReports validation: $($table.ValidationRule)"
    $table.Fields | ForEach-Object { "  $($_.Name):$($_.Type) default=$($_.DefaultValue)" }
    $data.Close()
} finally { $app.Quit(2) }
