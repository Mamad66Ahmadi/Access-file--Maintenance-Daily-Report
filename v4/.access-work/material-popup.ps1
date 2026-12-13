param([switch]$Install)
$ErrorActionPreference = 'Stop'
$front = Join-Path (Split-Path $PSScriptRoot) 'Maintenance Daily Reports.accdb'
$stage = Join-Path $PSScriptRoot 'material-work\material-popup-ready.accdb'
$manifest = Join-Path $PSScriptRoot 'material-work\material-popup.sha256'
if ($Install) {
    if (Test-Path ([IO.Path]::ChangeExtension($front, 'laccdb'))) { throw 'Close Maintenance Daily Reports.accdb before installing.' }
    $hashes = Get-Content -LiteralPath $manifest
    if ((Get-FileHash $front).Hash -ne $hashes[0] -or (Get-FileHash $stage).Hash -ne $hashes[1]) {
        throw 'The original or verified front end changed. Rebuild before installing.'
    }
    $backup = Join-Path $PSScriptRoot ('Maintenance Daily Reports - before material popup ' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.accdb')
    [IO.File]::Replace($stage, $front, $backup)
    "Installed. Backup: $backup"
    return
}

$source = [IO.File]::Open($front, 'Open', 'Read', 'ReadWrite')
try {
    $target = [IO.File]::Create($stage)
    try { $source.CopyTo($target) } finally { $target.Dispose() }
} finally { $source.Dispose() }
$original = (Get-FileHash $stage).Hash
[int[]]$body = 1604,1591,1601,1575,1611,32,1605,1608,1575,1583,32,1605,1608,1585,1583,32,1606,1740,1575,1586,32,1585,1575,32,1608,1575,1585,1583,32,1705,1606,1740,1583,32,1740,1575,32,1578,1740,1705,32,1711,1586,1740,1606,1607,1620,32,1606,1740,1575,1586,32,1576,1607,32,1605,1608,1575,1583,32,1585,1575,32,1576,1585,1583,1575,1585,1740,1583,46
[int[]]$caption = 1601,1740,1604,1583,32,1575,1604,1586,1575,1605,1740
function VbaString($characters) { ($characters | ForEach-Object { "ChrW($_)" }) -join ' & ' }
$message = ((0, 20, 40, 60) | ForEach-Object {
    VbaString $body[$_..([Math]::Min($_ + 19, $body.Count - 1))]
}) -join " & _`r`n            "
$title = VbaString $caption
$newLine = '        Call EntryMessageBox(Me.hWnd, StrPtr(' + $message + '), StrPtr(' + $title + '), _'
$flags = '            vbOKOnly Or vbExclamation Or vbMsgBoxRtlReading Or vbMsgBoxRight)'
$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 3
    $app.OpenCurrentDatabase($stage, $true)
    'Opened the working copy.'
    $app.DoCmd.OpenForm('Report Entry', 1)
    $module = $app.Forms.Item('Report Entry').Module
    $found = @(for ($line = 1; $line -le $module.CountOfLines; $line++) {
        if ($module.Lines($line, 1).Trim() -eq 'Me.lblStatus.Caption = "Enter the material needed, or uncheck Needs material."') { $line }
    })
    if ($found.Count -ne 1) { throw 'Expected one missing-material validation message.' }
    $position = $found[0]
    if ($module.Lines($position - 1, 1).Trim() -ne 'If Me.chkNeedsMaterial And IsNull(NullIfBlank(Me.txtMaterial)) Then' -or
        $module.Lines($position + 1, 1).Trim() -ne 'Me.txtMaterial.SetFocus') { throw 'Unexpected material validation block.' }
    $block = $newLine + "`r`n" + $flags
    $module.DeleteLines($position, 1)
    $module.InsertLines($position, $block)
    $app.DoCmd.Close(2, 'Report Entry', 1)
    'Saved the updated form.'
    $export = [IO.Path]::ChangeExtension($stage, 'form.txt')
    $app.SaveAsText(2, 'Report Entry', $export)
    $saved = [IO.File]::ReadAllText($export) -replace '\s+', ''
    if (!$saved.ToLowerInvariant().Contains(($block -replace '\s+', '').ToLowerInvariant())) {
        throw 'The saved modal warning does not match.'
    }
    $app.CloseCurrentDatabase()
} finally { $app.Quit(2) }
$original, (Get-FileHash $stage).Hash | Set-Content -LiteralPath $manifest -Encoding ASCII
'Verified the saved Persian popup and retained Material focus in Microsoft Access.'
