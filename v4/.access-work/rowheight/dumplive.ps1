$ErrorActionPreference = 'Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 800
Copy-Item "$dir\..\..\Maintenance Daily Reports.accdb" "$dir\live.accdb" -Force
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\live.accdb", $true)
  if (-not $app.CurrentDb()) { throw 'CurrentDb is null' }
  $app.SaveAsText(2, 'Report Grid Centered', "$dir\live-form.txt")
  $app.SaveAsText(2, 'Reports', "$dir\live-reports.txt")
  $sql = $app.CurrentDb().QueryDefs.Item('qryDailyReportGrid').SQL
  [IO.File]::WriteAllText("$dir\live-q.sql", $sql, [Text.Encoding]::ASCII)
  $mods = @($app.CurrentProject.AllModules) | ForEach-Object { $_.Name }
  [IO.File]::WriteAllText("$dir\live-modules.txt", ($mods -join "`r`n"), [Text.Encoding]::ASCII)
  $app.CloseCurrentDatabase()
  'dumped'
} finally { $app.Quit(2) }
