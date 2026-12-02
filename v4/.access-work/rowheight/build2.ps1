param(
    [string]$Source = 'Maintenance Daily Reports.accdb',
    [switch]$Verify,
    [switch]$Install
)
$ErrorActionPreference = 'Stop'
$root = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4'
$dir = "$root\.access-work\rowheight"
$stage = "$dir\stage.accdb"
$front = "$root\$Source"
$formName = 'Report Grid Centered'

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 800
foreach ($stale in @($stage, "$dir\stage.laccdb")) {
    if (Test-Path -LiteralPath $stale) { Remove-Item -LiteralPath $stale -Force }
}
Copy-Item -LiteralPath $front -Destination $stage -Force

# a standard module has to be imported from a file that starts with its name
$moduleText = Get-Content -LiteralPath "$dir\build\GridPreview.bas" -Raw -Encoding UTF8
Set-Content -LiteralPath "$dir\build\GridPreviewImport.bas" -Value ("Attribute VB_Name = `"GridPreview`"`r`n" + $moduleText) -Encoding UTF8

$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 1
    $app.OpenCurrentDatabase($stage, $false)
    $db = $app.CurrentDb()

    if ($app.CurrentProject.AllForms | Where-Object { $_.Name -eq $formName }) {
        $app.DoCmd.DeleteObject(2, $formName)
        Write-Output "deleted form $formName"
    }
    $app.LoadFromText(2, $formName, "$dir\build\form-final.txt")
    Write-Output "imported form"

    if ($app.CurrentProject.AllModules | Where-Object { $_.Name -eq 'GridPreview' }) {
        $app.DoCmd.DeleteObject(5, 'GridPreview')
        Write-Output "deleted module GridPreview"
    }
    $app.LoadFromText(5, 'GridPreview', "$dir\build\GridPreviewImport.bas")
    Write-Output "imported module GridPreview"

    $query = $db.QueryDefs.Item('qryDailyReportGrid')
    $sql = $query.SQL
    if ($sql -match 'DescriptionPreviewText') {
        Write-Output "query already patched"
    } else {
        $marker = 'R.Description,'
        if (($sql.Split($marker).Count - 1) -ne 1) {
            throw "expected one 'R.Description,' in qryDailyReportGrid, found $($sql.Split($marker).Count - 1)"
        }
        $sql = $sql.Replace($marker, 'R.Description, DescriptionPreview(R.Description) AS DescriptionPreviewText,')
        $query.SQL = $sql
        Write-Output "patched qryDailyReportGrid"
    }

    $form = $app.Application.CurrentProject.AllForms.Item($formName)
    Write-Output ("form registered: " + $form.Name)

    if ($Verify) {
        # opening the form compiles its module and runs the layout code
        $app.DoCmd.OpenForm($formName, 0, '', '', 0, 1)
        Start-Sleep -Milliseconds 900
        $f = $app.Forms.Item($formName)
        Write-Output ("recordcount=" + $f.RecordsetClone.RecordCount)
        Write-Output ("controls=" + $f.Controls.Count)
        Write-Output ("scrollbars=" + $f.ScrollBars + " selectors=" + $f.RecordSelectors + " view=" + $f.DefaultView)
        Write-Output ("description source=" + $f.Controls.Item('colDescription').ControlSource)
        Write-Output ("description width=" + $f.Controls.Item('colDescription').Width + " left=" + $f.Controls.Item('colDescription').Left)
        Write-Output ("description text=" + $f.Controls.Item('colDescription').Value)
        $rs = $f.RecordsetClone
        $rs.MoveFirst
        Write-Output ("first preview=[" + $rs.Fields.Item('DescriptionPreviewText').Value + "]")
        $rs.Close()
        $app.DoCmd.Close(2, $formName, 2)
    }

    $db.Close()
    Write-Output "build ok"
} finally {
    try { $app.Quit(2) } catch { }
}

if ($Install) {
    $lock = "$front.laccdb"
    if (Test-Path -LiteralPath $lock) { throw "database is still open: $lock" }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmm'
    $backup = "$root\.access-work\Before centred grid restyle $stamp.accdb"
    [IO.File]::Replace($stage, $front, $backup)
    Write-Output "installed; backup at $backup"
}
