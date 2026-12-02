$ErrorActionPreference = 'Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 700
$app = New-Object -ComObject Access.Application
try {
  $app.OpenCurrentDatabase("$dir\live.accdb", $true)
  $db = $app.CurrentDb()
  $rs = $db.OpenRecordset('SELECT Max(Len(Description)) AS L, Avg(Len(Description)) AS A, Count(*) AS N, Sum(IIf(Len(Description)>0,1,0)) AS W FROM DailyReports')
  Write-Output ("maxlen=" + $rs.Fields.Item('L').Value + " avglen=" + [math]::Round($rs.Fields.Item('A').Value,1) + " n=" + $rs.Fields.Item('N').Value + " withtext=" + $rs.Fields.Item('W').Value)
  $rs.Close()
  try { Write-Output ("eval=" + $app.Eval('JalaliDate(#12/1/2026#)')) } catch { Write-Output ('EVAL FAIL: ' + $_.Exception.Message) }
  $app.DoCmd.OpenForm('Reports', 0)
  Start-Sleep -Milliseconds 1500
  try {
    $rs = $db.OpenRecordset('SELECT Count(*) AS Total FROM qryDailyReportGrid')
    Write-Output ("gridcount=" + $rs.Fields.Item('Total').Value)
    $rs.Close()
  } catch { Write-Output ('Q FAIL: ' + $_.Exception.Message) }
  $app.DoCmd.Close(2, 'Reports', 1)
  $app.CloseCurrentDatabase()
} finally { $app.Quit(2) }
