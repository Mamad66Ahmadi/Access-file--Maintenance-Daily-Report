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
  $target = -1
  for ($i=0; $i -lt $lines.Count; $i++) { if ($lines[$i] -match '^\s+Name ="cmdRowHeight"$') { $target = $i; break } }
  $start = -1; $indent = 0
  for ($i=$target; $i -ge 0; $i--) { if ($lines[$i] -match '^(\s*)Begin CommandButton$') { $start = $i; $indent = $matches[1].Length; break } }
  $endToken = (' ' * $indent) + 'End'
  $end = -1
  for ($i=$start+1; $i -lt $lines.Count; $i++) { if ($lines[$i] -eq $endToken) { $end = $i; break } }
  $kept = New-Object System.Collections.Generic.List[string]
  for ($i=0; $i -lt $lines.Count; $i++) { if ($i -lt $start -or $i -gt $end) { $kept.Add($lines[$i]) } }
  [IO.File]::WriteAllLines($txt, $kept, (New-Object System.Text.UnicodeEncoding($false,$true)))
  "edited: removed $($end-$start+1) lines"
  $app.LoadFromText(2, $name, $txt)
  $names = @(); foreach ($f2 in $app.CurrentProject.AllForms) { $names += $f2.Name }
  "FORMS: " + ($names -join ' | ')
  $app.SaveAsText(2, 'Report Grid Centered', "$dir\work2.form.txt")
  $t2 = [IO.File]::ReadAllText("$dir\work2.form.txt", [Text.Encoding]::Unicode)
  "reloaded text has cmdRowHeight: " + ($t2 -match 'cmdRowHeight')
  "reloaded text length: " + $t2.Length
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
