$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb", $true)
  $app.DoCmd.OpenForm('Report Grid Centered', 1)
  $f = $app.Forms.Item('Report Grid Centered')
  foreach ($c in $f.Controls) {
    $r = $c.Name + " type=" + $c.ControlType
    foreach ($p in 'BackStyle','FontName','FontSize','ForeColor','TextAlign','TopMargin','LeftMargin') {
      try { $c.$p = $c.$p; $r += " $p=ok" } catch { $r += " $p=NO" }
    }
    $r
  }
  $app.DoCmd.Close(2,'Report Grid Centered',1)
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
