$sec = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security'
foreach ($key in (Get-ChildItem $sec -Recurse -ErrorAction SilentlyContinue)) {
  Write-Output ('KEY ' + $key.Name)
  $props = Get-ItemProperty $key.PSPath -ErrorAction SilentlyContinue
  if ($props) {
    $props.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' } | ForEach-Object {
      $n = $_.Name; $v = $props.$n
      Write-Output ('   ' + $n + ' = ' + $v)
    }
  }
}
