$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
$app = New-Object -ComObject Access.Application
$app.AutomationSecurity = 1
$app.OpenCurrentDatabase("$dir\base.accdb")
$out = New-Object System.Collections.Generic.List[string]
$db = $app.CurrentDb()
foreach ($q in $db.QueryDefs) { $out.Add("QUERY: " + $q.Name); $out.Add($q.SQL); $out.Add('') }
$rs = $db.OpenRecordset("SELECT COUNT(*) AS N, MAX(Len(Description)) AS L, AVG(Len(Description)) AS A, SUM(IIF(Len(Description)>100,1,0)) AS LongDesc FROM qryDailyReportGrid", 4)
$out.Add("DESC rows=" + $rs.Fields.Item("N").Value + " maxlen=" + $rs.Fields.Item("L").Value + " avglen=" + $rs.Fields.Item("A").Value + " over100=" + $rs.Fields.Item("LongDesc").Value)
$rs.Close()
$rs = $db.OpenRecordset("SELECT TOP 15 ReportID, Description FROM qryDailyReportGrid WHERE Len(Description)>60 ORDER BY Len(Description) DESC", 4)
while (-not $rs.EOF) {
  $out.Add("--- ReportID " + $rs.Fields.Item("ReportID").Value + " (len " + ([string]$rs.Fields.Item("Description").Value).Length + ")")
  $out.Add([string]$rs.Fields.Item("Description").Value)
  $rs.MoveNext
}
$rs.Close()
[IO.File]::WriteAllLines("$dir\inspect.txt", $out, (New-Object System.Text.UTF8Encoding($false)))
$app.CloseCurrentDatabase()
$app.Quit(2)
"done"
