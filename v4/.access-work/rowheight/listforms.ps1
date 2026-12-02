$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  "forms.count before=" + $app.Eval('Forms.Count')
  $app.DoCmd.OpenForm('Reports', 0)
  Start-Sleep -Milliseconds 1500
  "forms.count after=" + $app.Eval('Forms.Count')
  "loaded Reports=" + $app.Eval('CurrentProject.AllForms("Reports").IsLoaded')
  "sub name=" + $app.Eval('Forms("Reports").subReports.Name')
  "grid name=" + $app.Eval('Forms("Reports").subReports.Form.Name')
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
