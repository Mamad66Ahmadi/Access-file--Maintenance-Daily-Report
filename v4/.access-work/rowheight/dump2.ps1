$ErrorActionPreference = 'Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
$src = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\Maintenance Daily Reports.accdb'
Copy-Item $src "$dir\fresh.accdb" -Force
$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 1
    $app.OpenCurrentDatabase("$dir\fresh.accdb", $true)
    $app.SaveAsText(2, 'Report Grid Centered', "$dir\fresh-form.txt")
    $app.SaveAsText(2, 'Reports', "$dir\fresh-reports.txt")
    $app.SaveAsText(5, 'MaintenanceServices', "$dir\fresh-ms.bas")
    $names = @()
    foreach ($m in $app.CurrentProject.AllModules) { $names += $m.Name }
    $names | Set-Content "$dir\fresh-modules.txt" -Encoding UTF8
    $q = $app.CurrentDb().QueryDefs.Item('qryDailyReportGrid')
    $q.SQL | Set-Content "$dir\fresh-q.sql" -Encoding UTF8
    Write-Host ('controls=' + $app.Forms.Count)
    $app.CloseCurrentDatabase()
} finally { $app.Quit(2) }
Write-Host 'dumped'
