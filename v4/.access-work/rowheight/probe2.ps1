$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 400
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  $app.SaveAsText(2, 'Report Grid Centered', "$dir\staged-form.txt")
  $app.DoCmd.OpenForm('Reports', 0)
  Start-Sleep -Milliseconds 1500
  $g = $app.Forms.Item('Report Grid Centered')
  Write-Host ("form W=" + $g.Width + " InsideW=" + $g.InsideWidth + " InsideH=" + $g.InsideHeight + " ScrollBars=" + $g.ScrollBars + " RecSel=" + $g.RecordSelectors)
  Write-Host ("hdr H=" + $g.Section(1).Height + " det H=" + $g.Section(0).Height + " detH2=" + $g.Section(0).Height)
  for ($i = 0; $i -lt $g.Controls.Count; $i++) {
    $c = $g.Controls.Item($i)
    $cap = ''
    try { $cap = $c.Caption } catch {}
    $vis = ''
    try { $vis = $c.Visible } catch {}
    Write-Host ("  " + $i + " " + $c.Name + " sec=" + $c.Section + " t=" + $c.ControlType + " L=" + $c.Left + " T=" + $c.Top + " W=" + $c.Width + " H=" + $c.Height + " vis=" + $vis + " cap=[" + $cap + "]")
  }
} finally { try { $app.DoCmd.Close(2,'Reports',2) } catch {}; try { $app.CloseCurrentDatabase() } catch {}; $app.Quit(2) }
