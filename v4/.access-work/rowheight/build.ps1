$ErrorActionPreference = 'Stop'
$root = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4'
$dir = "$root\.access-work\rowheight"
$front = "$root\Maintenance Daily Reports.accdb"
$pristine = "$dir\pristine.accdb"
$stage = "$dir\stage.accdb"

function Color([string]$hex) {
    return [Convert]::ToInt32(($hex.Substring(4,2) + $hex.Substring(2,2) + $hex.Substring(0,2)), 16)
}
function TrySet($object, [string]$name, $value) {
    try { $object.$name = $value } catch { Write-Host ("  skipped {0}: {1}" -f $name, $_.Exception.Message) }
}

$navy   = Color '1E2D40'
$ink    = Color '22303F'
$muted  = Color '5A6B7F'
$accent = Color '2E9E8F'
$hair   = Color 'E3E9F0'
$alt    = Color 'F7F9FC'

Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
Copy-Item $pristine $stage -Force

$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 1
    $app.OpenCurrentDatabase($stage, $true)
    $db = $app.CurrentDb()
    $name = 'Report Grid Centered'

    # --- 1. take the button out of the form definition ---------------------
    $formText = "$dir\build\form-src.txt"
    $app.SaveAsText(2, $name, $formText)
    $lines = [IO.File]::ReadAllLines($formText, [Text.Encoding]::Unicode)
    $target = -1
    for ($i = 0; $i -lt $lines.Count; $i++) { if ($lines[$i] -match '^\s+Name ="cmdRowHeight"$') { $target = $i; break } }
    if ($target -lt 0) { throw 'cmdRowHeight not found in the form definition.' }
    $start = -1; $indent = 0
    for ($i = $target; $i -ge 0; $i--) { if ($lines[$i] -match '^(\s*)Begin CommandButton$') { $start = $i; $indent = $matches[1].Length; break } }
    $endToken = (' ' * $indent) + 'End'
    $end = -1
    for ($i = $start + 1; $i -lt $lines.Count; $i++) { if ($lines[$i] -eq $endToken) { $end = $i; break } }
    if ($start -lt 0 -or $end -lt 0) { throw 'Could not bound the button block.' }
    $kept = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($i -ge $start -and $i -le $end) { continue }
        if ($lines[$i] -match '^\s*Checksum\s*=') { continue }
        $kept.Add($lines[$i])
    }
    [IO.File]::WriteAllLines($formText, $kept, (New-Object System.Text.UnicodeEncoding($false, $true)))
    Write-Host ("removed {0} definition lines" -f ($end - $start + 1))

    $app.DoCmd.DeleteObject(2, $name)
    $app.LoadFromText(2, $name, $formText)

    # preview helpers live in their own module: importing a module persists it at once,
    # unlike edits made to an existing module through the VBE
    $previewBas = "$dir\build\GridPreview.bas"
    $body = [IO.File]::ReadAllText("$dir\build\ModuleExtra.txt") -replace '\r?\n', "`r`n"
    [IO.File]::WriteAllText($previewBas, ("Option Compare Database`r`nOption Explicit`r`n" + $body), [Text.Encoding]::ASCII)
    foreach ($moduleInfo in @($app.CurrentProject.AllModules)) {
        if ($moduleInfo.Name -eq 'GridPreview') { $app.DoCmd.DeleteObject(5, 'GridPreview') }
    }
    $app.LoadFromText(5, 'GridPreview', $previewBas)


    # --- 2. query: add the computed two line preview -----------------------
    $query = $db.QueryDefs.Item('qryDailyReportGrid')
    $sql = $query.SQL
    if ($sql -notmatch 'DescriptionPreview') {
        $needle = 'D.DepartmentName, R.Description,'
        if (($sql -split [regex]::Escape($needle)).Count -ne 2) { throw 'Could not locate the description column in qryDailyReportGrid.' }
        $query.SQL = $sql.Replace($needle, 'D.DepartmentName, R.Description, DescriptionPreview(R.Description) AS DescriptionPreview,')
    }

    # --- 3. styling --------------------------------------------------------
    $app.DoCmd.OpenForm($name, 1)
    $grid = $app.Forms.Item($name)
    Write-Host ("controls: {0}" -f $grid.Controls.Count)
    if ($grid.Controls.Count -lt 40) { throw 'The form lost controls during import.' }

    $header = $grid.Section(1)
    $detail = $grid.Section(0)
    $detail.Height = 720
    $detail.BackColor = 16777215
    $detail.AlternateBackColor = $alt
    TrySet $detail 'CanGrow' $false
    $header.Height = 400
    $header.BackColor = $navy

    foreach ($control in @($grid.Controls)) {
        if ($control.Section -eq 1 -and $control.ControlType -eq 100) {
            $control.Left = 0
            $control.Top = 100
            $control.Width = 100
            $control.Height = 200
            $control.BackStyle = 0
            $control.ForeColor = 16777215
            $control.FontName = 'Tahoma'
            $control.FontSize = 9
            $control.FontBold = -1
            $control.TextAlign = 2
        }
    }

    $description = $grid.Controls.Item('colDescription')
    foreach ($control in @($grid.Controls)) {
        if ($control.Section -ne 0) { continue }
        if ($control.ControlType -ne 109) { continue }
        if ($control.Name -eq 'colDepartmentID' -or $control.Name -eq 'colDescriptionSort') {
            $control.Visible = $false
            continue
        }
        TrySet $control 'BackStyle' 0
        TrySet $control 'BorderStyle' 0
        TrySet $control 'SpecialEffect' 0
        TrySet $control 'FontName' 'Tahoma'
        TrySet $control 'FontSize' 9
        TrySet $control 'ForeColor' $ink
        $control.TextAlign = 2
        $control.Top = 250
        $control.Height = 240
        TrySet $control 'TopMargin' 20
        TrySet $control 'LeftMargin' 40
        TrySet $control 'RightMargin' 40
        if ($control.Name -in @('colReportID', 'colReportDate', 'colJalaliDate')) { $control.ForeColor = $muted }
    }

    $check = $grid.Controls.Item('colActionList')
    TrySet $check 'Top' 250
    TrySet $check 'Height' 240

    $description.ControlSource = 'DescriptionPreview'
    $description.FontName = 'Tahoma'
    $description.FontSize = 9
    $description.FontBold = 0
    $description.ForeColor = $ink
    $description.TextAlign = 3
    $description.Left = 14800
    $description.Top = 160
    $description.Width = 6000
    $description.Height = 420
    $description.ScrollBars = 0
    TrySet $description 'EnterKeyBehavior' $false
    TrySet $description 'TopMargin' 0
    TrySet $description 'LeftMargin' 60
    TrySet $description 'RightMargin' 60
    TrySet $description 'BackStyle' 0
    TrySet $description 'BorderStyle' 0
    $description.ControlTipText = 'Long descriptions end with a dotted mark. Double-click the row to open the full report.'

    foreach ($control in @($grid.Controls)) {
        if ($control.Section -eq 0 -and $control.ControlType -eq 100 -and $control.Width -le 100 -and $control.Height -le 100 -and -not $control.Caption) {
            $control.Visible = $false
        }
    }

    $accentBar = $app.CreateControl($name, 101, 1, '', 'lnHeaderAccent', 0, 372, 20000, 28)
    $accentBar.BackColor = $accent
    $accentBar.BackStyle = 1
    $accentBar.BorderStyle = 0
    $rule = $app.CreateControl($name, 101, 0, '', 'lnRowDivider', 0, 706, 20000, 14)
    $rule.BackColor = $hair
    $rule.BackStyle = 1
    $rule.BorderStyle = 0

    $grid.ScrollBars = 2
    $grid.DividingLines = $false
    $grid.RecordSelectors = $false
    $grid.NavigationButtons = $false
    $grid.Width = 32000

    # --- 4. code -----------------------------------------------------------
    $module = $grid.Module
    $module.DeleteLines(1, $module.CountOfLines)
    $module.AddFromString(([IO.File]::ReadAllText("$dir\build\GridModule.txt") -replace '\r?\n', "`r`n"))

    $app.DoCmd.Close(2, $name, 1)
    $app.CloseCurrentDatabase()
    Write-Host 'staged'
} finally {
    $app.Quit(2)
}
