<#
 @file       register-deploy.ps1
 @brief      Registriert OutlookM365TodoAddIn im klassischen Outlook (Microsoft 365) direkt aus einem
             veroeffentlichten ClickOnce-Ordner (z. B. D:\OutlookM365TodoAddIn, das zweite Deploy-Ziel
             PUBDIR2 aus build.cmd) statt aus bin\Debug\bin\Release.
 @author     Gerhard Lustig <gerhard@lustig.at>
 @version    1.1.0
 @date       2026-12-26
 @history
   1.1.0 (2026-12-26) - Outlook 2612 (ab Build 16.0.20729.20032) laedt HKCU-Add-ins nur mit
                        DWORD Consent=2 (undokumentiert, siehe MS Q&A 6100464 / OutlookOkan #63).
                        Consent=2 wird jetzt gesetzt. Schluessel werden nur noch angelegt, wenn sie
                        fehlen: New-Item -Force hat vorhandene Werte (u. a. Consent und andere
                        Eintraege in DoNotDisableAddinList) geloescht.
   1.0.0 (2026-12-13) - Initial release. Gegenstueck zu register.ps1 (das immer den lokalen Build-
                        Ordner registriert) - hier wird stattdessen ein beliebiger ClickOnce-Publish-
                        Ordner registriert, Standard: D:\OutlookM365TodoAddIn (PUBDIR2 aus build.cmd).

 Aufruf:  powershell -NoProfile -ExecutionPolicy Bypass -File register-deploy.ps1 [-Path D:\OutlookM365TodoAddIn]
 Hinweis: Nur fuer das KLASSISCHE Outlook (OUTLOOK.EXE). Das "neue Outlook" laedt keine VSTO/COM-Add-ins.
#>
param(
    [string]$Path = 'D:\OutlookM365TodoAddIn'
)
$ErrorActionPreference = 'Stop'
$name = 'OutlookM365TodoAddIn'
$vsto = Join-Path $Path "$name.vsto"
if (-not (Test-Path -LiteralPath $vsto)) { throw "[register-deploy] Nicht gefunden: $vsto - zuerst dorthin veroeffentlichen (build.cmd)." }

$manifest = ([Uri](Resolve-Path -LiteralPath $vsto).Path).AbsoluteUri + '|vstolocal'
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
Write-Host "[register-deploy] $key -> $manifest (Consent=2)"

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
            Write-Host "[register-deploy] DisabledItems-Eintrag entfernt: $($p.Name)"
        }
    }
}

if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) {
    Write-Host '[register-deploy] Outlook laeuft - bitte neu starten, damit das Add-in geladen wird.'
}
Write-Host '[register-deploy] OK'
