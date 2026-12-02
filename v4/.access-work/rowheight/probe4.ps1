$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
Copy-Item "$dir\pristine.accdb" "$dir\stage.accdb" -Force
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb", $true)
  $app.DoCmd.OpenForm('Report Grid Centered', 1)
  $grid = $app.Forms.Item('Report Grid Centered')
  $c = $grid.Controls.Item('cmdRowHeight')
  "found: " + ($null -ne $c)
  "psObject methods: " + (($grid.Controls.PSObject.Methods | Select-Object -ExpandProperty Name) -join ',')
  try { $c.SetFocus() ; "setfocus ok" } catch { "setfocus fail: " + $_.Exception.Message }
  try { $app.DoCmd.RunCommand(1710); "runcmd ok" } catch { "runcmd fail: " + $_.Exception.Message }
  Start-Sleep -Milliseconds 300
  $still = $true
  try { $null = $grid.Controls.Item('cmdRowHeight'); $still = $true } catch { $still = $false }
  "still there: $still"
  "control count: " + $grid.Controls.Count
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
