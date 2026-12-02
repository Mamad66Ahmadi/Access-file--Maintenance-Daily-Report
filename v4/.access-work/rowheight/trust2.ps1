$sec = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security'
Get-ChildItem $sec -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
  $name = $_.Name.Replace('HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Access\Security','')
  Write-Output ('KEY ' + $name)
  (Get-Item $_.PSPath).Property | ForEach-Object { Write-Output ('   ' + $_ + ' = ' + (Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).$_) }
}
