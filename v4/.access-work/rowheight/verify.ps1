$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  try { Write-Host ("preview: " + $app.Eval('DescriptionPreview("hello world")')) } catch { Write-Host ("EVAL FAIL: " + $_.Exception.Message) }
  try { $rs = $app.CurrentDb().OpenRecordset('SELECT TOP 3 ReportID, DescriptionPreview FROM qryDailyReportGrid'); Write-Host ("query ok " + $rs.RecordCount) } catch { Write-Host ("QUERY FAIL: " + $_.Exception.Message) }
  try { $app.RunCommand(125) } catch {}
} finally { try { $app.CloseCurrentDatabase() } catch {}; $app.Quit(2) }
