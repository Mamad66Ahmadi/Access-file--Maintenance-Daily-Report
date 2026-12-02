$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage|base\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 600
Copy-Item "$dir\..\..\Maintenance Daily Reports.accdb" "$dir\stage.accdb" -Force
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  $out = New-Object System.Collections.Generic.List[string]
  $app.DoCmd.OpenForm('Report Grid Centered', 1)
  $f = $app.Forms.Item('Report Grid Centered')
  $out.Add("Detail H=" + $f.Section(0).Height + " Back=" + $f.Section(0).BackColor + " Alt=" + $f.Section(0).AlternateBackColor)
  $out.Add("Header H=" + $f.Section(1).Height)
  $out.Add("Form W=" + $f.Width + " InsideW=" + $f.InsideWidth)
  foreach ($c in $f.Controls) {
    $s = "CTL " + $c.Name + " type=" + $c.ControlType + " sec=" + $c.Section + " L=" + $c.Left + " T=" + $c.Top + " W=" + $c.Width + " H=" + $c.Height
    if ($c.ControlType -ne 102 -and $c.ControlType -ne 101) { $s += " Font=" + $c.FontName + "/" + $c.FontSize + " Align=" + $c.TextAlign + " Back=" + $c.BackColor + " CS=" + $c.ControlSource + " SB=" + $c.ScrollBars + " CF=" + $c.FormatConditions.Count }
    $out.Add($s)
  }
  $cap = $f.Caption
  $out.Add("Caption=" + $cap)
  $app.DoCmd.Close(2, 'Report Grid Centered')
  $db = $app.CurrentDb()
  $out.Add("=== qryDailyReportGrid")
  $out.Add($db.QueryDefs.Item('qryDailyReportGrid').SQL)
  $names = @()
  foreach ($v in $app.VBE.ActiveVBProject.VBComponents) { $names += $v.Name }
  $out.Add("COMPONENTS: " + ($names -join ', '))
  $m = $app.VBE.ActiveVBProject.VBComponents.Item('Form_Report Grid Centered').CodeModule
  $out.Add("grid module lines=" + $m.CountOfLines)
  $mm = $app.VBE.ActiveVBProject.VBComponents.Item('MaintenanceServices').CodeModule
  $out.Add("MaintenanceServices lines=" + $mm.CountOfLines + " hasGridPixels=" + [bool]($mm.Lines(1,$mm.CountOfLines) -match 'GridDescriptionPixels'))
  $rm = $app.VBE.ActiveVBProject.VBComponents.Item('Form_Reports').CodeModule
  $out.Add("Reports lines=" + $rm.CountOfLines + " hasFitGridColumns=" + [bool]($rm.Lines(1,$rm.CountOfLines) -match 'FitGridColumns'))
  [IO.File]::WriteAllLines("$dir\front-check.txt", $out, (New-Object System.Text.UTF8Encoding($false)))
} finally {
  $app.CloseCurrentDatabase()
  $app.Quit(2)
}
"done"
