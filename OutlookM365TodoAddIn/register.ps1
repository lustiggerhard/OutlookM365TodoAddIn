<#
 @file       register.ps1
 @brief      Registriert OutlookM365TodoAddIn direkt aus dem Build-Ordner im klassischen Outlook (Microsoft 365)
 @author     Gerhard Lustig <gerhard@lustig.at>
 @version    1.0.0
 @date       2026-11-10
 @history
   1.0.0 (2026-11-10) - Initial release. Hintergrund: Der HKCU-Addins-Key des 2021-Add-ins war
                        verschwunden -> Outlook hat es nicht mehr geladen. Dieses Skript legt ihn
                        neu an (wie Visual Studio bei F5, mit |vstolocal) und raeumt Resiliency-
                        Sperren auf.

 Aufruf:  powershell -NoProfile -ExecutionPolicy Bypass -File register.ps1 [-Configuration Debug|Release]
 Hinweis: Nur fuer das KLASSISCHE Outlook (OUTLOOK.EXE). Das "neue Outlook" laedt keine VSTO/COM-Add-ins.
#>
param(
    [ValidateSet('Debug', 'Release')]
    [string]$Configuration = 'Release'
)
$ErrorActionPreference = 'Stop'
$name   = 'OutlookM365TodoAddIn'
$vsto   = Join-Path $PSScriptRoot "bin\$Configuration\$name.vsto"
if (-not (Test-Path $vsto)) { throw "[register] Nicht gefunden: $vsto - zuerst bauen." }

$manifest = ([Uri](Resolve-Path $vsto).Path).AbsoluteUri + '|vstolocal'
$key = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$name"
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Description  -Value 'Outlook M365 Todo Add-In'
Set-ItemProperty $key -Name FriendlyName -Value $name
Set-ItemProperty $key -Name Manifest     -Value $manifest
Set-ItemProperty $key -Name LoadBehavior -Value 3 -Type DWord
Set-ItemProperty $key -Name RequireShutdownNotification -Value 1 -Type DWord
Write-Host "[register] $key -> $manifest"

# Add-in vor automatischem Deaktivieren durch Outlook ("langsames Add-in") schuetzen
$dnd = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList'
New-Item $dnd -Force | Out-Null
Set-ItemProperty $dnd -Name $name -Value 1 -Type DWord

# Eventuelle Sperreintraege (DisabledItems) fuer dieses Add-in entfernen
$dis = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DisabledItems'
if (Test-Path $dis) {
    $props = Get-ItemProperty $dis
    foreach ($p in $props.PSObject.Properties | Where-Object { $_.Value -is [byte[]] }) {
        $txt = [Text.Encoding]::Unicode.GetString($p.Value)
        if ($txt -match [regex]::Escape($name)) {
            Remove-ItemProperty $dis -Name $p.Name
            Write-Host "[register] DisabledItems-Eintrag entfernt: $($p.Name)"
        }
    }
}

if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) {
    Write-Host '[register] Outlook laeuft - bitte neu starten, damit das Add-in geladen wird.'
}
Write-Host '[register] OK'
