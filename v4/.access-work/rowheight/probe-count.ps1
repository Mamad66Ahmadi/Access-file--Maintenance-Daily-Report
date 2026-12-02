$ErrorActionPreference = 'Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 700
$app = New-Object -ComObject Access.Application
try {
  $app.OpenCurrentDatabase("$dir\live.accdb", $true)
  $db = $app.CurrentDb()
  $rs = $db.OpenRecordset('SELECT Count(*) AS Total FROM DailyReports')
  Write-Output ("rows=" + $rs.Fields.Item('Total').Value)
  $rs.Close()
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $rs = $db.OpenRecordset('SELECT Count(*) AS Total FROM qryDailyReportGrid')
  $n = $rs.Fields.Item('Total').Value
  $rs.Close()
  $sw.Stop()
  Write-Output ("gridcount=" + $n + " ms=" + $sw.ElapsedMilliseconds)
  $rs = $db.OpenRecordset('SELECT Max(Len(Description)) AS L FROM DailyReports')
  Write-Output ("maxlen=" + $rs.Fields.Item('L').Value)
  $rs.Close()
  $rs = $db.OpenRecordset('SELECT Avg(Len(Description)) AS A FROM DailyReports')
  Write-Output ("avglen=" + [math]::Round($rs.Fields.Item('A').Value,1))
  $rs.Close()
  $rs = $db.OpenRecordset('SELECT Count(*) AS N FROM DailyReports WHERE Len(Description) > 0')
  Write-Output ("withtext=" + $rs.Fields.Item('N').Value)
  $rs.Close()
  $app.CloseCurrentDatabase()
} finally { $app.Quit(2) }
