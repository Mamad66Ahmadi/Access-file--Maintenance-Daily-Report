$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
Copy-Item "$dir\pristine.accdb" "$dir\stage.accdb" -Force
$txt = "$dir\work.form.txt"
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb", $true)
  $name = 'Report Grid Centered'
  $app.SaveAsText(2, $name, $txt)
  $lines = [IO.File]::ReadAllLines($txt, [Text.Encoding]::Unicode)
  "lines=" + $lines.Count
  $target = -1
  for ($i=0; $i -lt $lines.Count; $i++) { if ($lines[$i] -match '^\s+Name ="cmdRowHeight"$') { $target = $i; break } }
  "target=$target"
  $start = -1; $indent = 0
  for ($i=$target; $i -ge 0; $i--) { if ($lines[$i] -match '^(\s*)Begin CommandButton$') { $start = $i; $indent = $matches[1].Length; break } }
  "start=$start indent=$indent :: " + $lines[$start]
  $end = -1
  $endToken = (' ' * $indent) + 'End'
  for ($i=$start+1; $i -lt $lines.Count; $i++) { if ($lines[$i] -eq $endToken) { $end = $i; break } }
  "end=$end :: " + $lines[$end]
  $kept = New-Object System.Collections.Generic.List[string]
  for ($i=0; $i -lt $lines.Count; $i++) { if ($i -lt $start -or $i -gt $end) { $kept.Add($lines[$i]) } }
  [IO.File]::WriteAllLines($txt, $kept, (New-Object System.Text.UnicodeEncoding($false,$true)))
  $app.LoadFromText(2, $name, $txt)
  $app.DoCmd.OpenForm($name, 1)
  $f = $app.Forms.Item($name)
  $gone = $true; try { $null = $f.Controls.Item('cmdRowHeight') } catch { $gone = $false }
  "control gone: $gone ; controls=" + $f.Controls.Count + " ; detailH=" + $f.Section(0).Height
  $app.DoCmd.Close(2, $name, 1)
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
