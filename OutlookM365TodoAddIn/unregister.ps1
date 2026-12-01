<#
 @file       unregister.ps1
 @brief      Entfernt die Outlook-Registrierung von OutlookM365TodoAddIn (Gegenstueck zu register.ps1)
 @author     Gerhard Lustig <gerhard@lustig.at>
 @version    1.0.0
 @date       2026-11-10
 @history
   1.0.0 (2026-11-10) - Initial release
#>
$name = 'OutlookM365TodoAddIn'
$key  = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$name"
if (Test-Path $key) { Remove-Item $key -Recurse -Force; Write-Host "[unregister] entfernt: $key" }
else { Write-Host "[unregister] nicht registriert: $key" }
$dnd = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList'
if (Test-Path $dnd) { Remove-ItemProperty $dnd -Name $name -ErrorAction SilentlyContinue }
