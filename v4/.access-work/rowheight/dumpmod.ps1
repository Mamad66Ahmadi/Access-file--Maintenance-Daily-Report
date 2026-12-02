$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
$app = New-Object -ComObject Access.Application
$app.AutomationSecurity = 1
$app.OpenCurrentDatabase("$dir\base.accdb")
$app.SaveAsText(5, 'MaintenanceServices', "$dir\Module.txt")
$app.CloseCurrentDatabase()
$app.Quit(2)
"done"
