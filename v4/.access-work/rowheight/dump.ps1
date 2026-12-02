$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
$app = New-Object -ComObject Access.Application
$app.AutomationSecurity = 1
$app.OpenCurrentDatabase("$dir\base.accdb")
$cp = $app.CurrentProject
"Forms:"
foreach ($f in $cp.AllForms) { "  " + $f.Name }
"Modules:"
foreach ($m in $cp.AllModules) { "  " + $m.Name }
$app.SaveAsText(2, 'Reports', "$dir\Reports.form.txt")
$app.SaveAsText(2, 'Report Grid Centered', "$dir\Grid.form.txt")
"Saved"
$app.CloseCurrentDatabase()
$app.Quit(2)
