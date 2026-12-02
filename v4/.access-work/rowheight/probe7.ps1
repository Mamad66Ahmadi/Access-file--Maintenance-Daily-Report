$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb", $true)
  "has cmdRowHeight: " + (($app.CurrentProject.AllForms | Where-Object { $_.Name -eq 'Report Grid Centered' }).Name)
  $app.DoCmd.OpenForm('Report Grid Centered', 1)
  $f = $app.Forms.Item('Report Grid Centered')
  "controls=" + $f.Controls.Count
  foreach ($c in $f.Controls) {
    $t = ''
    try { $t = $c.ControlType } catch { $t = 'ERR' }
    $n = ''
    try { $n = $c.Name } catch { $n = 'ERR' }
    $s = ''
    try { $s = $c.Section } catch { $s = 'ERR' }
    "$n type=$t sec=$s"
  }
  $app.DoCmd.Close(2, 'Report Grid Centered', 1)
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
