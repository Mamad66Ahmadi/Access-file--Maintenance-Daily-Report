Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes

$root = [System.Windows.Automation.AutomationElement]::RootElement
$cond = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ClassNameProperty, 'NUIDialog')

$dialogs = $root.FindAll([System.Windows.Automation.TreeScope]::Children, $cond)
Write-Output ("dialogs: " + $dialogs.Count)

foreach ($d in $dialogs) {
    Write-Output ("==== " + $d.Current.Name + "  hwnd=" + $d.Current.NativeWindowHandle)
    $all = $d.FindAll([System.Windows.Automation.TreeScope]::Descendants,
        [System.Windows.Automation.Condition]::TrueCondition)
    foreach ($e in $all) {
        $n = $e.Current.Name
        if ([string]::IsNullOrWhiteSpace($n)) { continue }
        Write-Output ("  [" + $e.Current.ControlType.ProgrammaticName + "] " + $n)
    }
}
