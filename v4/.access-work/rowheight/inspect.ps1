$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
$app = New-Object -ComObject Access.Application
$app.AutomationSecurity = 1
$app.OpenCurrentDatabase("$dir\base.accdb")
$out = New-Object System.Collections.Generic.List[string]
$db = $app.CurrentDb()
foreach ($q in $db.QueryDefs) { $out.Add("QUERY: " + $q.Name); $out.Add($q.SQL); $out.Add('') }
$app.DoCmd.OpenForm('Report Grid Centered', -1)
$f = $app.Forms.Item('Report Grid Centered')
$out.Add("Grid form name: " + $f.Name + "  CurrentView=" + $f.CurrentView)
$d = $f.Section(0)
$out.Add("Detail Height=" + $d.Height + " BackColor=" + $d.BackColor + " AltBack=" + $d.AlternateBackColor + " FontSize=" + $d.FontSize + " FontName=" + $d.FontName)
$h = $f.Section(1)
$out.Add("Header Height=" + $h.Height + " BackColor=" + $h.BackColor + " FontSize=" + $h.FontSize)
foreach ($c in $f.Controls) {
  $line = "CTL " + $c.Name + " type=" + $c.ControlType + " section=" + $c.Section + " L=" + $c.Left + " T=" + $c.Top + " W=" + $c.Width + " H=" + $c.Height
  if ($c.ControlType -ne 102 -and $c.ControlType -ne 101) {
    $line += " Font=" + $c.FontName + "/" + $c.FontSize + " Align=" + $c.TextAlign + " BackColor=" + $c.BackColor + " SpecialEffect=" + $c.SpecialEffect + " BorderStyle=" + $c.BorderStyle
    $line += " CFcount=" + $c.FormatConditions.Count
  }
  $out.Add($line)
  if ($c.FormatConditions.Count -gt 0) {
    foreach ($fc in $c.FormatConditions) { $out.Add("   CF: " + $fc.Expression1 + " back=" + $fc.BackColor + " fore=" + $fc.ForeColor + " weight=" + $fc.FontWeight) }
  }
}
$rs = $db.OpenRecordset("SELECT COUNT(*) AS N, MAX(Len(Description)) AS L, AVG(Len(Description)) AS A, SUM(IIF(Len(Description)>120,1,0)) AS Long FROM qryDailyReportGrid", 4)
$out.Add("DESC rows=" + $rs.Fields.Item("N").Value + " maxlen=" + $rs.Fields.Item("L").Value + " avglen=" + $rs.Fields.Item("A").Value + " over120=" + $rs.Fields.Item("Long").Value)
$rs.Close()
[IO.File]::WriteAllLines("$dir\inspect.txt", $out, (New-Object System.Text.UTF8Encoding($false)))
$app.CloseCurrentDatabase()
$app.Quit(2)
"done"
