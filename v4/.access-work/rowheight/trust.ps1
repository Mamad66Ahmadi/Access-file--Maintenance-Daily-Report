$sec = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security'
if (-not (Test-Path $sec)) { 'no security key'; exit }
'VBAWarnings = ' + (Get-ItemProperty $sec -ErrorAction SilentlyContinue).VBAWarnings
'TrustedDocuments = ' + ((Get-ItemProperty "$sec\Trusted Documents" -ErrorAction SilentlyContinue).DisableTrustedDocuments)
$loc = "$sec\Trusted Locations"
if (Test-Path $loc) {
  Get-ChildItem $loc -ErrorAction SilentlyContinue | ForEach-Object {
    $p = Get-ItemProperty $_.PSPath
    Write-Output ($_.PSChildName + ' | ' + $p.Path + ' | sub=' + $p.AllowSubfolders)
  }
} else { 'no trusted locations key' }
