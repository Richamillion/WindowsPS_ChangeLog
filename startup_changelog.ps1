# WindowsPS_ChangeLog - Copyright (C) 2025 Richamillion (https://github.com/Richamillion)
# Licensed under the GNU General Public License v3.0. Keep this notice when you share or change this file.

$machine = hostname
$dateTime = Get-Date -Format "yyyyMMdd_HHmmss"
$changeLogsFolder = "SOMEPATH"
Get-WmiObject -Class Win32_Product | Select-Object -Property Name, Version | Sort-Object Name | Export-Csv "$changeLogsFolder\$machine.startup.$dateTime.csv" -NoTypeInformation
