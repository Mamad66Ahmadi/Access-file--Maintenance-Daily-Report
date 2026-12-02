$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  foreach ($m in $app.CurrentProject.AllModules) { Write-Host ("mod " + $m.Name) }
  try { $app.SaveAsText(5, 'GridSelfTest', "$dir\staged-selftest.bas"); Write-Host 'saved module' } catch { Write-Host ("SAVE FAIL " + $_.Exception.Message) }
  Write-Host ("db is " + [bool]$app.CurrentDb())
} finally { try { $app.CloseCurrentDatabase() } catch {}; $app.Quit(2) }
