$loc = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\MaintenanceDailyReportsDev'
New-Item -Path $loc -Force | Out-Null
New-ItemProperty -Path $loc -Name 'Path' -Value 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $loc -Name 'AllowSubfolders' -Value 1 -PropertyType DWord -Force | Out-Null
New-ItemProperty -Path $loc -Name 'Description' -Value 'Maintenance Daily Reports project folder' -PropertyType String -Force | Out-Null
'added'
