$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
Copy-Item "$dir\pristine.accdb" "$dir\stage.accdb" -Force
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb", $true)
  $app.SaveAsText(2, 'Report Grid Centered', "$dir\work.form.txt")

  # A: unedited, new name
  Copy-Item "$dir\work.form.txt" "$dir\a.form.txt" -Force
  try { $app.LoadFromText(2, 'ZZPlain', "$dir\a.form.txt"); "A load ok" } catch { "A fail: " + $_.Exception.Message }

  # B: checksum line removed, new name
  $lines = [IO.File]::ReadAllLines("$dir\work.form.txt", [Text.Encoding]::Unicode)
  $kept = New-Object System.Collections.Generic.List[string]
  foreach ($l in $lines) { if ($l -notmatch '^\s*Checksum\s*=') { $kept.Add($l) } }
  [IO.File]::WriteAllLines("$dir\b.form.txt", $kept, (New-Object System.Text.UnicodeEncoding($false,$true)))
  try { $app.LoadFromText(2, 'ZZNoSum', "$dir\b.form.txt"); "B load ok" } catch { "B fail: " + $_.Exception.Message }

  $names = @(); foreach ($f2 in $app.CurrentProject.AllForms) { $names += $f2.Name }
  "FORMS: " + ($names -join ' | ')
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
