$ErrorActionPreference = 'Stop'
$front = Join-Path (Split-Path $PSScriptRoot) 'Maintenance Daily Reports.accdb'
$stage = Join-Path $PSScriptRoot 'Persian prompt verified.accdb'
Copy-Item $front $stage -Force
$original = (Get-FileHash $stage).Hash
$app = New-Object -ComObject Access.Application
try {
    $app.OpenCurrentDatabase($stage, $true)
    $app.DoCmd.OpenForm('Report Entry', 1)
    $module = $app.Forms.Item('Report Entry').Module
    $found = @()
    for ($line = 1; $line -le $module.CountOfLines; $line++) {
        if ($module.Lines($line,1) -match '^\s*ConfirmDiscard = \(EntryMessageBox\(Me.hWnd, StrPtr\("') { $found += $line }
    }
    if ($found.Count -ne 1) { throw 'Unexpected discard handler.' }
    function Expr($value) { ($value.ToCharArray() | ForEach-Object { 'ChrW(' + [int]$_ + ')' }) -join ' & ' }
    $body = 'تغییرات ذخیره نشده‌اند. بدون ذخیره خارج می‌شوید؟'
    $caption = 'بستن گزارش'
    $message = Expr $body
    $title = Expr $caption
    $replacement = "    ConfirmDiscard = (EntryMessageBox(Me.hWnd, StrPtr($message), StrPtr($title), _"
    $module.ReplaceLine($found[0], $replacement)
    $app.DoCmd.Close(2,'Report Entry',1)
    $app.CloseCurrentDatabase()
    $app.OpenCurrentDatabase($stage, $true)
    $app.DoCmd.OpenForm('Report Entry', 1)
    $module = $app.Forms.Item('Report Entry').Module
    if ($module.Lines($found[0],1).Trim() -ne $replacement.Trim()) { throw 'Saved prompt differs.' }
    if ([string]$app.Eval($title) -cne $caption -or [string]$app.Eval($message) -cne $body) { throw 'Unicode verification failed.' }
    $app.DoCmd.Close(2,'Report Entry',2)
    $app.CloseCurrentDatabase()
    'Verified saved form and Persian title and message.'
} finally { $app.Quit(2) }
if (Test-Path ([IO.Path]::ChangeExtension($front, 'laccdb'))) { throw 'Report database still open.' }
if ((Get-FileHash $front).Hash -ne $original) { throw 'Source changed; rebuild first.' }
$backup = Join-Path $PSScriptRoot ('Before Persian prompt ' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.accdb')
[IO.File]::Replace($stage, $front, $backup)
"Installed. Backup: $backup"
