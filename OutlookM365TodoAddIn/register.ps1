<#
 @file       register.ps1
 @brief      Registriert OutlookM365TodoAddIn direkt aus dem Build-Ordner im klassischen Outlook (Microsoft 365)
 @author     Gerhard Lustig <gerhard@lustig.at>
 @version    1.1.0
 @date       2026-12-26
 @history
   1.1.0 (2026-12-26) - Outlook 2612 (ab Build 16.0.20729.20032) laedt HKCU-Add-ins nur mit
                        DWORD Consent=2 (undokumentiert, siehe MS Q&A 6100464 / OutlookOkan #63).
                        Consent=2 wird jetzt gesetzt. Schluessel werden nur noch angelegt, wenn sie
                        fehlen: New-Item -Force hat vorhandene Werte (u. a. Consent und andere
                        Eintraege in DoNotDisableAddinList) geloescht.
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
# Nur anlegen, wenn er fehlt - New-Item -Force wuerde vorhandene Werte (Consent) loeschen
if (-not (Test-Path $key)) { New-Item $key -Force | Out-Null }
Set-ItemProperty $key -Name Description  -Value 'Outlook M365 Todo Add-In'
Set-ItemProperty $key -Name FriendlyName -Value $name
Set-ItemProperty $key -Name Manifest     -Value $manifest
Set-ItemProperty $key -Name LoadBehavior -Value 3 -Type DWord
Set-ItemProperty $key -Name RequireShutdownNotification -Value 1 -Type DWord
# Outlook 2612+: ohne Consent=2 setzt Outlook beim Start Consent=1 und LoadBehavior=2
Set-ItemProperty $key -Name Consent      -Value 2 -Type DWord
Write-Host "[register] $key -> $manifest (Consent=2)"

# Add-in vor automatischem Deaktivieren durch Outlook ("langsames Add-in") schuetzen
$dnd = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList'
if (-not (Test-Path $dnd)) { New-Item $dnd -Force | Out-Null }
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
