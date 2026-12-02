$ErrorActionPreference = 'Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 700
$app = New-Object -ComObject Access.Application
try {
  $app.OpenCurrentDatabase("$dir\live.accdb", $true)
  $db = $app.CurrentDb()
  $sb = New-Object System.Text.StringBuilder
  foreach ($q in $db.QueryDefs) {
    [void]$sb.AppendLine('=== ' + $q.Name)
    [void]$sb.AppendLine($q.SQL)
  }
  [IO.File]::WriteAllText("$dir\live-queries.txt", $sb.ToString(), [Text.Encoding]::UTF8)
  $app.CloseCurrentDatabase()
  'ok'
} finally { $app.Quit(2) }
