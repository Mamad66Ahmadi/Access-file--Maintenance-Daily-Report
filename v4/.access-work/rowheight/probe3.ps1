$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  $app.DoCmd.OpenForm('Reports', 0)
  Start-Sleep -Milliseconds 1200
  $app.LoadFromText(5, 'GridProbe', "$dir\build\Probe.bas")
  $app.Run('GridProbeRun')
  "PROBE: " + $app.Eval('TempVars("probe")')
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
