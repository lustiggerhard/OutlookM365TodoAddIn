# OutlookM365TodoAddIn

VSTO-Add-in für das klassische Outlook (Microsoft 365): Monatskalender und Terminliste in einem Task Pane rechts im Outlook-Hauptfenster.

---

## 🇩🇪 Deutsch

### Funktionen

- Monatskalender mit Kalenderwochen; Tage mit Terminen fett (mehrtägige Termine auf allen Tagen)
- Terminliste ab dem gewählten Tag (bis 90 Tage), gruppiert nach Tag: *Heute*, *Gestern*, *Morgen*, Wochentag oder Datum
- Kategoriefarbe als Balken und aufgehellter Zeilenhintergrund
- Doppelklick auf einen Termin öffnet ihn (bei Serien: Einzeltermin oder ganze Serie)
- Doppelklick auf einen Kalendertag legt einen neuen Termin an
- Kontextmenü: *Reply All With Email*, *Delete Appointment*
- Ribbon-Schalter *Task Toggle* zum Ein-/Ausblenden; Sichtbarkeit und Breite werden gespeichert
- Automatische Aktualisierung bei Kalenderänderungen, bei Tageswechsel, nach Standby und alle 30 Minuten
- Mehrere Postfächer: Einstellung `Accounts` (leer = alle Stores)

### Voraussetzungen

| Komponente | Version |
|---|---|
| Outlook | Microsoft 365, **klassisches** Outlook (das „neue Outlook" lädt keine VSTO-Add-ins) |
| .NET Framework | 4.8 |
| VSTO Runtime | 10.0 oder höher |
| Visual Studio | mit Workload *Office/SharePoint-Entwicklung* |
| Code-Signing-Zertifikat | im Zertifikatsspeicher des Benutzers (Manifeste werden per Thumbprint signiert, siehe `.csproj`) |

### Build

```cmd
OutlookM365TodoAddIn\build.cmd
```

`build.cmd` erledigt der Reihe nach:

1. `pre-build.bat` – Git-Commit des aktuellen Stands
2. ClickOnce-`ApplicationVersion` hochzählen
3. Rebuild + Publish (Release)
4. Publish-Ausgabe nach `PUBDIR` kopieren (Standard `D:\temp\publish-m365`), ältere Versionsordner löschen
5. `register.ps1` – Add-in im klassischen Outlook registrieren
6. `post-publish.bat` – `git push`

### Installation

- **Entwicklungsrechner:** `build.cmd` registriert das Add-in direkt aus `bin\Release` (`register.ps1`). Entfernen mit `unregister.ps1`.
- **Andere Rechner:** `setup.exe` aus dem Publish-Ordner ausführen, Outlook neu starten. Das Code-Signing-Zertifikat bzw. dessen Root-CA muss dort vertrauenswürdig sein.

### Projektstruktur

```
OutlookM365TodoAddIn/
├── ThisAddIn.cs                 # Einstieg: Task Pane, Outlook-Events, Timer
├── AppointmentsControl.cs       # Monatskalender + Terminliste
├── FormRecurringOpen.cs         # Dialog: Einzeltermin oder Serie
├── TodoRibbonAddIn.cs           # Ribbon-Schalter
├── OutlookHelper.cs             # SMTP-Adresse eines Empfängers ermitteln
├── Constants.cs                 # Texte
├── Properties/                  # AssemblyInfo, Settings, Resources
├── build.cmd                    # Build + Publish + Registrierung + Push
├── pre-build.bat / post-publish.bat
└── register.ps1 / unregister.ps1
```

### Fehlerprotokoll

Fehler und Abläufe über 1 Sekunde werden nach `%TEMP%\OutlookM365TodoAddIn.log` geschrieben.

### Bekannte Probleme

| Problem | Ursache | Lösung |
|---|---|---|
| Add-in wird beim Start deaktiviert | Erkennung langsamer Add-ins | `register.ps1` trägt es in `Resiliency\DoNotDisableAddinList` ein |
| Add-in wird nicht geladen | Registrierung fehlt oder „neues Outlook" aktiv | `register.ps1` ausführen; klassisches Outlook verwenden |
| Task Pane leer nach Outlook-Update | VSTO-Cache | `%LOCALAPPDATA%\assembly\dl3` löschen, Outlook neu starten |

### Lizenz

MIT, siehe [license.md](license.md). Basiert auf einem Open-Source-Outlook-Add-in von 2013; Weiterentwicklung durch Gerhard Lustig.

### Kontakt

**Gerhard Lustig** · gerhard@lustig.at · netz24.at

---

## 🇬🇧 English

### Features

- Month calendar with week numbers; days with appointments in bold (multi-day appointments on every day)
- Appointment list from the selected day (up to 90 days), grouped by day
- Category colour as bar and lightened row background
- Double-click an appointment to open it (recurring: single occurrence or series)
- Double-click a calendar day to create a new appointment
- Context menu: *Reply All With Email*, *Delete Appointment*
- Ribbon toggle *Task Toggle*; visibility and width are persisted
- Automatic refresh on calendar changes, day change, resume from standby and every 30 minutes
- Multiple mailboxes: setting `Accounts` (empty = all stores)

### Requirements

Classic Outlook (Microsoft 365), .NET Framework 4.8, VSTO Runtime 10.0+, Visual Studio with the Office/SharePoint workload, a code-signing certificate in the user's certificate store.

### Build and installation

Run `OutlookM365TodoAddIn\build.cmd` (commit, version bump, rebuild + publish, copy to `PUBDIR`, register in Outlook, push). On other machines run `setup.exe` from the publish folder and restart Outlook.

### Error log

`%TEMP%\OutlookM365TodoAddIn.log`

### License

MIT, see [license.md](license.md). Based on an open-source Outlook add-in from 2013; further development by Gerhard Lustig.
