$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 400
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  try { Write-Host ('preview1: [' + $app.Eval('DescriptionPreview("hello world this is a longer sentence that will wrap onto more lines maybe")') + ']') } catch { Write-Host ('EVAL FAIL: ' + $_.Exception.Message) }
  $long = ("Lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor incididunt ut labore et dolore magna aliqua " * 3)
  try { Write-Host ('preview2: [' + $app.Eval('DescriptionPreview("' + $long + '")') + ']') } catch { Write-Host ('EVAL2 FAIL: ' + $_.Exception.Message) }
  try { $rs = $app.CurrentDb().OpenRecordset('SELECT TOP 3 ReportID, DescriptionPreview FROM qryDailyReportGrid'); Write-Host ('rows ' + $rs.RecordCount); while (-not $rs.EOF) { Write-Host ('  ' + $rs.Fields(0).Value + ' => [' + $rs.Fields(1).Value + ']'); $rs.MoveNext() }; $rs.Close() } catch { Write-Host ('QUERY FAIL: ' + $_.Exception.Message) }
} finally { try { $app.CloseCurrentDatabase() } catch {}; $app.Quit(2) }
