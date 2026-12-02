$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { -not $_.MainWindowTitle } | Stop-Process -Force
Start-Sleep -Milliseconds 400
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  foreach ($m in @($app.CurrentProject.AllModules)) { if ($m.Name -eq 'GridSelfTest') { $app.DoCmd.DeleteObject(5,'GridSelfTest') } }
  try { $app.LoadFromText(5, 'GridSelfTest', "$dir\build\GridSelfTest.bas") } catch { Write-Host ('IMPORT: ' + $_.Exception.Message) }
  $app.DoCmd.OpenForm('Reports', 0)
  Start-Sleep -Milliseconds 1500
  try { $app.Run('SelfTestDump') } catch { Write-Host ('RUN: ' + $_.Exception.Message) }
  Write-Host 'ran'
} finally { try { $app.CloseCurrentDatabase() } catch {}; $app.Quit(2) }
