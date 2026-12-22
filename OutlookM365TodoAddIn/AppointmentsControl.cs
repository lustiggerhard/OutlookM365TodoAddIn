/**
 * @file    AppointmentsControl.cs
 * @brief   UserControl: Monatskalender + Terminliste.
 * @author  Gerhard Lustig <gerhard@lustig.at>
 * @version 2.27.0
 * @date    2026-12-22
 * @history
 *   2.27.0 2026-12-22  Ladezeit verringert (Log: Läufe von 1,0 bis 5,9 s bei 53-57 Terminen):
 *                      - Neue Klasse ApptInfo: Start/End werden je Termin einmal beim Laden gelesen, die
 *                        Anzeigefelder erst, wenn der Termin tatsächlich angezeigt wird. Sortieren, Filtern
 *                        und ein Neuaufbau aus dem Cache brauchen keine COM-Zugriffe mehr.
 *                      - Fette Tage kommen aus dem Termin-Cache statt aus einer zweiten Abfrage über alle
 *                        Stores; der Cache beginnt dafür GRID_LEAD_DAYS früher. _gridCache und
 *                        READ_BUDGET_MS entfallen.
 *                      - Kategorien (Name, Farbe) werden pro Ladevorgang nur einmal abgefragt.
 *                      - Log: Erstladung und langsame Läufe mit Auslöser und Teilzeiten.
 *   2.26.0 2026-12-13  Heute-/Auswahl-Markierung im Monatskalender mit abgerundeten Ecken (4px,
 *                      wie der native Fluent-Datumsnavigator) statt eckiger Füllung: neue
 *                      RoundedLabel-Klasse (OnPaintBackground, GraphicsPath mit AddArc) statt
 *                      einfachem Label für die Tageszellen. Unmarkierte Tage bleiben eckig.
 *   2.25.0 2026-12-13  Normale (nicht-fette) Tageszahlen eine Spur leichter: "Segoe UI Variable
 *                      Text Light" statt Regular für _fontDay (Fallback auf GetCalendarFontFamily(),
 *                      falls die Light-Variante fehlt). Per Bitmap-Tintenmessung (dunkle Pixel
 *                      gezählt) bestätigt: ~23 % weniger "Tinte" als Regular — spürbar leichter,
 *                      nicht nur geraten. Fette Tage/Titel (_fontBold) und Wochentag-Köpfe
 *                      (_fontHdr) unverändert.
 *   2.24.0 2026-12-13  Bugfix (live in Outlook aufgetreten): KW-Spalte brach zweistellige Zahlen
 *                      ("49" usw.) Ziffer für Ziffer um und lief optisch über mehrere Zeilen
 *                      hinweg ineinander. Ursache: 30px Spaltenbreite minus 8px rechtem Padding
 *                      (aus 2.23.0) ließ bei 8,5pt nur noch ~1px Luft für zweistellige Zahlen —
 *                      zu knapp, je nach Schrift-Metrik/DPI kippte es in Zeilenumbruch. Fix:
 *                      Spaltenbreite 30→36px (KW_COL_WIDTH-Konstante, auch vom "<"-Button
 *                      verwendet), Padding 8→6px, zusätzlich AutoEllipsis=true auf CalKWLbl als
 *                      Sicherheitsnetz (erzwingt eine einzelne Zeile, kürzt nötigenfalls mit "…",
 *                      bricht aber nie mehr um).
 *   2.23.0 2026-12-13  Wochennummern-Spalte (CalKWLbl: "#"-Header + 49/50/.../1) sitzt wegen
 *                      TextAlign=MiddleCenter+Dock=Fill zu nahe an der selbst gezeichneten rechten
 *                      Trennlinie — im nativen Outlook-Datumsnavigator ist dort deutlich mehr Abstand.
 *                      Padding(0,0,8,0) ergänzt: zentrierter Text rutscht dadurch nach links von der
 *                      Linie weg. Per isoliertem Render-Test (eigenes WinForms-Testprojekt, Padding
 *                      0/6/8/10 nebeneinander) geprüft, 8px gewählt — sichtbarer Abstand zur Linie,
 *                      ohne an den linken Zellenrand zu stoßen.
 *   2.22.0 2026-12-13  Monatstitel exakt mittig zwischen "<" und ">" wie im nativen Outlook-
 *                      Datumsnavigator: Navigationszeile ist jetzt ein eigenes Panel (navRow,
 *                      Dock=Top) statt Zeile 0 der TableLayoutPanel — "<" Dock=Left (30px, wie
 *                      KW-Spalte), ">" Dock=Right (Breite = aktuelle Tagesspaltenbreite, bei
 *                      Resize neu berechnet), _calMonthLbl Dock=Fill dazwischen zentriert den Titel
 *                      unabhängig vom Home-Symbol. Home-Symbol (_calNavHome) belegt keine eigene
 *                      Spalte mehr, sondern schwebt als zuletzt hinzugefügtes Control über dem Titel,
 *                      Position wird im selben Resize-Handler links neben ">" nachgeführt.
 *                      TableLayoutPanel tbl verliert dadurch Zeile 0 (RowCount 8 → 7, KW-Header wird
 *                      neue Zeile 0, Tageszeilen 1–6 statt 2–7); panelCalendar.Height-Summe (navH +
 *                      hdrRowH + 6·rowH + Rand + sep.Height) unverändert, nur navH kommt jetzt von
 *                      navRow.Height statt einer Tabellenzeile. NavigateMonth/CalDay_Click unverändert.
 *   2.21.0 2026-12-13  KW-Spalte (CalKWLbl: "#"-Header + Wochennummern 49/50/.../1) von
 *                      SystemColors.GrayText auf SystemColors.ControlText umgefärbt — Pixelvergleich
 *                      mit dem nativen Outlook-Datumsnavigator zeigte dort identisch dunkle Farbe für
 *                      Wochentag-Köpfe UND Wochennummern (Graustufen-Minimum je 58), bei uns waren die
 *                      Wochennummern mit GrayText (RGB 109,109,109) deutlich heller als die MO/DI/…-
 *                      Köpfe (ControlText, RGB 0,0,0). Per Bitmap-Rendervergleich bestätigt: neue Farbe
 *                      jetzt sichtbar schwarz statt grau. Trennlinie rechts der Spalte (LightGray)
 *                      unverändert. Buchstabenabstand MO/DI geprüft (Lücke/Großbuchstabenhöhe nativ
 *                      ≈0,235 vs. unsere ≈0,267) — minimaler, kaum wahrnehmbarer Unterschied, reine
 *                      Charakteristik von "Segoe UI Variable Text" ohne risikoarme Korrektur über
 *                      WinForms-Label-Properties; nicht geändert.
 *   2.20.0 2026-12-13  Monatskalender-Schrift vergrößert: Rückmeldung "Schrift wirkt klein" nach dem
 *                      Wechsel auf "Segoe UI Variable Text" (2.19.0). Bitmap-Messung (GDI+, 34pt für
 *                      pixelgenauen Vergleich ohne Rundungsrauschen) zeigt: Ziffern-/Großbuchstaben-
 *                      höhe von "Segoe UI Variable Text" ist bei gleicher Punktgröße nicht kleiner
 *                      als bei klassischem "Segoe UI" (Verhältnis ~1,0, teils sogar etwas größer) —
 *                      der Eindruck kommt also nicht von einer kleineren Schriftmetrik. Trotzdem auf
 *                      Nutzer-Feedback hin angehoben: _fontBold/_fontHdr/_fontDay 8,5 → 9,5pt,
 *                      _fontKW proportional 7,5 → 8,5pt. rowH/navH/hdrRowH in InitCalendarControls()
 *                      hängen bereits dynamisch von Font.Height ab und wachsen automatisch mit;
 *                      panelCalendar.Height-Berechnung bleibt formelbasiert, kein Abschneiden.
 *   2.19.0 2026-12-13  Monatskalender-Schrift korrigiert: Zielschrift "Segoe UI Web (West European)"
 *                      existiert nicht mehr und war auf diesem Rechner nicht installiert — Fallback
 *                      griff lautlos auf normales "Segoe UI" zurück. Jetzt "Segoe UI Variable Text"
 *                      (echte Schrift des Datumsnavigators im neuen Outlook/Fluent-UI), mit Fallback
 *                      auf "Segoe UI". Per Bitmap-Rendervergleich geprüft: "Segoe UI Variable Text"
 *                      mit FontStyle.Bold (synthetisch fett) trifft Rundung/Strichstärke des Monats-
 *                      titels im Original besser als "Segoe UI" Bold oder die echte "…Semibold"-
 *                      Family (zu dünn). Die "…Semibold/…Display/…Small"-Varianten werden von GDI
 *                      z. T. auf 32 Zeichen gekappt registriert — "Segoe UI Variable Text" bleibt
 *                      darunter und wurde deshalb der "…Display/…Small"-Variante vorgezogen.
 *   2.18.0 2026-12-13  Monatskalender an den Datumsnavigator des neuen Outlook angeglichen:
 *                      Wochentag-Köpfe GROSS (MO/DI/MI/DO/FR/SA/SO statt Mo/Di/Mi/Do/Fr/Sa/So),
 *                      KW-Spaltenkopf "#" statt "KW".
 *   2.17.0 2026-12-03  COM-Objekte freigeben (ComUtil, Best-Practice-Review):
 *                      - Termin-Cache: der abgelöste Cache wird nach dem Neuaufbau der Liste freigegeben
 *                        (nicht davor: die alten Zeilen halten noch Verweise). InvalidateAndRefresh setzt
 *                        den Cache nur noch über _cacheYear = -1 als veraltet, statt ihn zu verwerfen.
 *                      - Store, Kalenderordner, Items und die Termine von GetBoldDates werden nach Gebrauch
 *                        freigegeben; ebenso die Zwischen-Items in GetAppointmentsInRange/CollectAppointments.
 *                      - Dispose gibt den Cache frei.
 *                      - Termine, die ein offenes Kontextmenü oder ein Dialog (Öffnen/Löschen) noch braucht,
 *                        werden beim Cache-Austausch nicht sofort freigegeben (_deferredRelease), sondern erst,
 *                        wenn sie nicht mehr in Gebrauch sind (_contextMenuAppt/_openAppt). Menü und modale
 *                        Dialoge pumpen Timer-Nachrichten, ein Refresh kann also währenddessen laufen.
 *   2.16.0 2026-12-03  Fehlerbereinigung nach Code-Review:
 *                      - GetBoldDates: bei Abbruch durch READ_BUDGET_MS wird das unvollständige Ergebnis
 *                        nicht mehr in _gridCache abgelegt (fette Tage fehlten sonst bis zum nächsten
 *                        InvalidateAndRefresh).
 *                      - OnHandleCreated: Erstladung über den Resize-Debounce-Timer abgesichert, falls nach
 *                        dem Anlegen des Task Panes kein Resize-Ereignis mehr kommt.
 *   2.15.1 2026-12-01  Farben aus dem Outlook-Screenshot: Balken ohne Kategorie #1985D8, Heute im
 *                      Monatskalender #0072C6 mit weißer Schrift (statt #EDEBE9 aus 2.15.0); Heute hat
 *                      Vorrang vor der Auswahl, damit es auch ausgewählt blau bleibt.
 *                      Fix: Klick auf einen Tag im selben Monat hat die Markierung des ausgewählten
 *                      Tages nicht aktualisiert (Kalender wurde nur bei Monatswechsel/neuen Daten
 *                      neu gesetzt) — jetzt auch bei geänderter Auswahl (_calendarSelBuilt).
 *   2.15.0 2026-12-01  Farbe #EDEBE9 (_accentBg): Balken von Terminen ohne Kategorie (statt Farbe
 *                      nach Frei/Gebucht-Status) und Heute im Monatskalender (statt SteelBlue mit
 *                      weißer Schrift, jetzt normale Schrift). Ausgewählter Tag bleibt hellblau.
 *   2.14.1 2026-12-01  Rücknahme aus 2.14.0: Hintergrund wieder weiß (SystemColors.Window), Terminzeilen
 *                      mit Kategorie wieder mit aufgehellter Kategoriefarbe (Lighten 0.80).
 *                      Trennlinie unter dem Kalender schwarz. Balken 9 px / BAR_MIN_H und
 *                      HDR_ITEM_GAP bleiben.
 *   2.14.0 2026-12-01  Optik an Outlook angeglichen. Maße in Code-Pixeln; laut Screenshot vom 01.12.
 *                      ist 1 Code-px ≈ 1,2 Bildschirm-px (COL_BAR 10 → 12 px am Schirm):
 *                      - Hintergrund von Kalender und Terminliste #EDEBE9 (_paneBg); Terminzeilen ohne
 *                        aufgehellte Kategoriefarbe — die Kategorie zeigt nur noch der Balken.
 *                      - Balken 9 px breit (≈ 11 px am Schirm); einzeilige Termine mindestens
 *                        BAR_MIN_H = 26 px hoch (≈ 31 px am Schirm).
 *                      - Datums-Header: Label genau Schrifthöhe, darunter HDR_ITEM_GAP = 7 px
 *                        (≈ 8 px am Schirm) bis zum Termin.
 *                      - Lighten() entfernt (unbenutzt).
 *   2.13.0 2026-12-01  Trennlinie unter dem Monatskalender (wie Outlook-Kalenderbereich): eigenes
 *                      Panel unten im panelCalendar, Linie mit SEP_ABOVE px Abstand unter dem Kalender
 *                      und SEP_BELOW px Abstand zum ersten Listeneintrag (ersetzt CAL_LIST_GAP).
 *                      Abstand Datums-Header → erster Termin des Tages 2 → 7 px (HDR_ITEM_GAP).
 *   2.12.3 2026-12-01  Terminliste luftiger: Abstand Monatskalender → erster Eintrag 5 → 10 px
 *                      (CAL_LIST_GAP); Abstand Datums-Header → erster Termin des Tages +2 px (HDR_ITEM_GAP).
 *   2.12.2 2026-12-01  PERF_TRACE von const auf static readonly: keine Warnung CS0162 (unerreichbarer
 *                      Code) mehr, wenn die Messung abgeschaltet ist. Verhalten unverändert.
 *   2.12.1 2026-12-01  Laufzeitmessung ausgewertet und abgeschaltet (PERF_TRACE = false). Ergebnis:
 *                      Laden 8–29 ms, fette Tage 7–16 ms, Kalender 65–75 ms, Liste 120–190 ms
 *                      (16–18 Termine); jede Aktion unter 0,25 s, kein Handlungsbedarf.
 *   2.12.0 2026-12-01  Bereinigung + Laufzeitmessung:
 *                      - Messprotokoll (PERF_TRACE): pro Aufbau Auslöser, Laden/Sortieren/Kalender/
 *                        Filter/Liste in ms und Anzahl Termine → %TEMP%\OutlookM365TodoAddIn.log.
 *                        Nach der Auswertung PERF_TRACE auf false setzen.
 *                      - RetrieveData() entfernt (reiner Durchreicher ohne externe Aufrufer).
 *                      - CalNavBtn: unbenutzter Parameter foreColor entfernt.
 *   2.11.1 2026-11-30  Monatswechsel mit < / >: die Terminliste folgt jetzt dem angezeigten Monat
 *                      (NavigateMonth). Auswahl springt auf den Monatsersten, im aktuellen Monat
 *                      auf heute. Bisher wurde nur der Monatskalender umgeschaltet.
 *   2.11.0 2026-11-30  Bereinigung nach den Messungen vom 30.11.:
 *                      - Ferien-Ansicht (2.9.0) entfernt: das Lesen von AllDayEvent/Betreff/Kategorie
 *                        für alle Termine eines Halbjahres blockierte Outlook ~60 s pro Refresh.
 *                      - Fette Tage pro Monatsraster (GetBoldDates): stimmen auch beim Blättern,
 *                        mehrtägige Termine markieren jeden Tag. Es werden nur Start/End gelesen
 *                        (gemessen: Millisekunden); Zeitbudget READ_BUDGET_MS als Sicherung.
 *                      - Abfragezeitraum beginnt RANGE_PAD_DAYS früher: Termine, die vor dem Monat
 *                        bzw. Raster beginnen und hineinreichen, werden mitgeladen (Filterform
 *                        unverändert [Start] >= / [End] <=).
 *                      - Filterdatum: Tag immer >= 13. Messung: Outlook las '11/01/2026' auf diesem
 *                        System als 11. Jänner (Tag/Monat), '02/28/2027' als 28. Feber. Mit Tag >= 13
 *                        ist MM/dd/yyyy in beiden Lesarten eindeutig; die Grenzen werden dafür nach
 *                        außen verschoben, exakt gefiltert wird im Code.
 *                      - Items.Count nicht mehr verwendet (liefert bei IncludeRecurrences 2147483647).
 *                      - Diagnose-Trace entfernt; Log() schreibt nur noch Fehler und Abläufe > 1 s.
 *   2.10.6 2026-11-30  Ferien-Ansicht abgeschaltet (HOLIDAY_VIEW_ENABLED = false): die Ferien-Abfrage
 *                      blockierte Outlook ~60 s pro Refresh (Messung: 71 Termine in 68 s), Ursache
 *                      ungeklärt. Terminliste und fette Tage sind davon unabhängig.
 *   2.10.5 2026-11-30  Ferien-Abfrage (GetGridInfo): Termine zuerst nur einsammeln, Eigenschaften erst
 *                      danach lesen — gleiches Muster wie die Terminliste (174 Termine in ~20 ms).
 *                      Messung: Eigenschaftszugriff während des Durchlaufs brauchte ~1 s pro Termin
 *                      (71 Termine in 68 s).
 *   2.10.4 2026-11-30  Rücknahme "fette Tage pro Monatsraster" aus 2.10.0 (Rasterabfrage brauchte 60 s):
 *                      fette Tage wieder aus dem Termin-Cache (_boldedDates, Starttag) wie 2.9.4;
 *                      Rasterabfrage liest wieder nur Ferien, Schleife exakt wie 2.9.4 (zuerst
 *                      AllDayEvent, weitere Eigenschaften nur bei ganztägigen Terminen).
 *                      Bekannt offen (wie 2.9.4): fette Tage fehlen beim Blättern außerhalb des
 *                      geladenen Zeitraums; mehrtägige Termine markieren nur den Starttag.
 *   2.10.3 2026-11-30  Diagnose: Zeitmessung der Teilschritte (Items/Sort/Restrict/Count, Durchlauf,
 *                      Eigenschaftszugriffe) pro Store im Log — GetGridInfo brauchte 60 s.
 *   2.10.2 2026-11-30  Rücknahme der Filter-Umstellung aus 2.10.0 (Outlook hing beim Start):
 *                      GetAppointmentsInRange wieder exakt wie 2.9.4 ([Start] >= / [End] <=,
 *                      MM/dd/yyyy invariant, IncludeRecurrences → Sort → Restrict, Count-Prüfung);
 *                      Abfragezeiträume wie 2.9.4 (Monat + 90 Tage; Raster ± HOLIDAY_LOOKAROUND).
 *                      Alle übrigen Korrekturen aus 2.10.0 bleiben. Bekannt offen: Termine, die vor
 *                      dem Abfragezeitraum beginnen, fehlen weiterhin (wie in 2.9.4).
 *   2.10.1 2026-11-30  Diagnose: verschluckte Exceptions werden nach %TEMP%\OutlookM365TodoAddIn.log
 *                      geschrieben (Log()); Filterstring + Trefferzahl pro Abfrage protokolliert.
 *                      Sicherheitsgrenze MAX_ITEMS_PER_QUERY beim Durchlaufen der Restrict-Ergebnisse
 *                      (IncludeRecurrences kann bei fehlerhaftem Filter endlos liefern).
 *   2.10.0 2026-11-30  Fehlerbereinigung nach Code-Review:
 *                      - Restrict-Filter auf Überlappung umgestellt ([Start] <= Ende AND [End] >= Start):
 *                        Termine, die vor dem Zeitraum beginnen und hineinreichen, fehlten bisher.
 *                        Datumsstring laut Outlook-Doku im regionalen Format ("g", CurrentCulture).
 *                        Reihenfolge Sort → IncludeRecurrences → Restrict; Count nicht mehr verwendet.
 *                      - Fette Tage + Ferien in einer Abfrage pro Monatsraster (_gridCache): fette Tage
 *                        stimmen jetzt auch beim Blättern; mehrtägige Termine markieren alle Tage.
 *                        HOLIDAY_LOOKAROUND entfällt (durch Überlappungsfilter nicht mehr nötig).
 *                      - RetrieveAppointments: try/catch pro Store (Store ohne Kalender warf COMException).
 *                      - Tages-Header: Vergleich über das volle Datum statt nur Tag + Jahr.
 *                      - Kategorien: Trennung an ',' und ';' (Windows-Listentrennzeichen sList);
 *                        Kategorie-Lookup abgesichert.
 *                      - Eigener ToolTip für die Terminliste, RemoveAll() vor jedem Neuaufbau
 *                        (keine Referenzen auf entsorgte Zeilen mehr).
 *                      - Reply All / Löschen / Öffnen mit try/catch; leere Adressen übersprungen;
 *                        FormRecurringOpen per using entsorgt.
 *                      - Timer-Callbacks über SafeRetrieve(); Timer + ToolTips werden in Dispose entsorgt.
 *                      - DarkMaroon: abgedunkeltes Maroon statt DarkKhaki.
 *   2.9.4  2026-11-28  Monatskalender-Schrift: "Segoe UI Web (West European)" (wie Outlook-Datums-
 *                      navigator); Fallback "Segoe UI", falls die Schrift nicht installiert ist.
 *   2.9.3  2026-11-28  Terminliste 5 px nach unten (mehr Abstand zum Monatskalender): panelCalendar
 *                      um CAL_LIST_GAP höher; Höhenbudget der Liste passt sich automatisch an.
 *   2.9.2  2026-11-28  Monatskalender: Abstand unter dem Monat verkleinert — Zeile Monat/Navigation
 *                      (Font+6) und Wochentag-Zeile (Font+4) kompakter, Kalender rückt nach oben.
 *                      Tageszeilen unverändert; panelCalendar-Höhe passend berechnet.
 *   2.9.1  2026-11-28  Monatskalender: Schrift wie nativer Outlook-Datumsnavigator — Segoe UI
 *                      (_fontBold/_fontDay/_fontHdr), Wochentag-Köpfe 8.0 Bold→8.5 Regular in
 *                      normaler Textfarbe (statt Grau). Terminliste-Fonts unverändert.
 *   2.9.0  2026-11-28  Monatskalender: Ferien-Ansicht. Ganztägige Termine mit "Ferien" im Betreff
 *                      oder in der Kategorie färben ihre Tage im Monatskalender hellgrün ein
 *                      (Tooltip = Betreff). Heute/Auswahl behalten ihre Farbe. Terminliste
 *                      unverändert. Eigene Abfrage pro angezeigtem Monat (Cache, wird bei
 *                      InvalidateAndRefresh geleert), unabhängig vom Termin-Cache.
 *   2.8.5  2026-11-26  Terminliste: Datum + Wochentag (_fontListHdr 7.5→8.5) 1pt größer;
 *                      Header-Höhe mindestens Header-Font + 2, damit nichts abgeschnitten wird.
 *   2.8.4  2026-11-26  Terminliste: Terminbetreff (_fontEmoji) nicht mehr fett (Bold→Regular).
 *   2.8.3  2026-11-26  Terminliste: Datum + Wochentag (_fontListHdr) nicht mehr fett (Bold→Regular).
 *   2.8.2  2026-11-26  Terminliste: Uhrzeit (_fontSmall 7.0→8.0) 1pt größer.
 *   2.8.1  2026-09-25  Versions-Label ganz an die Unterkante des Terminbereichs (lag 49px
 *                      zu hoch). Liegt jetzt im freigehaltenen STATUSBAR_H-Streifen,
 *                      Terminliste reserviert daher keine Extra-Höhe mehr.
 *   2.8.0  2026-09-25  ClickOnce-Version (z.B. "v1.0.0.29") klein/grau rechts unten im
 *                      Terminbereich. Gelesen aus OutlookM365TodoAddIn.dll.manifest neben
 *                      der installierten DLL (Assembly.CodeBase, nicht Location — VSTO
 *                      Shadow-Copy); Fallback AssemblyVersion. Terminliste reserviert die
 *                      Label-Höhe, damit nichts überlappt.
 *   2.7.9  2026-06-30  Terminliste: Uhrzeit (_fontSmall 7.5→7.0) und Datum + Wochentag
 *                      (_fontListHdr 8.0→7.5) je 0.5pt zurückgenommen.
 *   2.7.8  2026-06-30  Terminliste: Uhrzeit (_fontSmall 6.5→7.5) sowie Datum + Wochentag
 *                      (_fontListHdr 7.0→8.0) je 1pt größer.
 *   2.7.7  2026-06-21  Schriftfarbe nach echtem WCAG-2.x-Kontrast: sRGB→linear, relative
 *                      Luminanz, Kontrastverhältnis Weiß vs. Schwarz — die Farbe mit dem
 *                      höheren Verhältnis gewinnt (Crossover L ≈ 0.179). Ersetzt die feste
 *                      Rec.601-Luminanzschwelle.
 *   2.7.6  2026-06-21  Kontrastschwelle 0.55 → 0.72: rötliche/blaue Kacheln bekommen weiße
 *                      Schrift (kein Schwarz auf Rot), nur sehr helle (Orange/Gelb) bleiben
 *                      schwarz. Gilt für Titel und Ort.
 *   2.7.5  2026-06-21  Hintergrund auf 50% (Lighten 0.90 → 0.50). Termin-Schrift je 1pt
 *                      kleiner: Titel 8.5→7.5, Ort/Uhrzeit 7.5→6.5.
 *   2.7.4  2026-06-21  Termin-Hintergrund auf 90% aufgehellt (Lighten 0.15 → 0.90);
 *                      Balken behält Vollfarbe.
 *   2.7.3  2026-06-21  Peach-Kategorie (MotoGP-Orange) auf vollen Orange-Ton #F5A030
 *                      gesetzt — war PeachPuff (blass). Abstand zwischen Terminen 4→6px.
 *   2.7.2  2026-06-21  Header außerhalb dieser Woche Reihenfolge "Datum Wochentag"
 *                      (25.06.2026 Donnerstag). Farbbalken wieder Vollfarbe (Darken
 *                      zurückgenommen). Abstand zwischen Terminen 2→4px.
 *   2.7.1  2026-06-21  Header außerhalb dieser Woche jetzt Wochentag + Datum ("Donnerstag
 *                      25.06.2026"); Header-Font 8.0→7.0. Farbbalken abgedunkelt (Darken 0.70).
 *                      Tagesabstand 13→7px. Fix Render-Overflow: Spacer-/Gap-Panels bekommen
 *                      Margin 0 — Default-Margin (3px) verfälschte das Höhenbudget, dadurch
 *                      wurden mehr Termine eingehängt als real ins Panel passen.
 *   2.7.0  2026-06-21  Outlook-Angleich: Datums-Header einzeilig (Heute/Gestern/Morgen,
 *                      sonst Wochentag in dieser Woche, außerhalb dd.MM.yyyy) — _fontListDay
 *                      entfernt. Grundfarben satter (Orange #F5A030, Maroon #8B3050,
 *                      Blue #2060C0), Hintergrund nur noch Lighten 0.15. Fonts: Titel 8.0→8.5,
 *                      Ort 7.0→7.5. Zeilenhöhe enger (Titel-Font + 1). Tagesgruppen-Abstand
 *                      13px vor jedem neuen Tages-Header.
 *   2.6.1  2026-06-21  Kontrast/Dichte: Zeilen-Hintergrund noch kräftiger (Lighten 0.50 → 0.45),
 *                      Zeilenhöhe kompakter (Titel-Font + 2 statt _fontBold + 6). Schriftfarbe
 *                      luminanzabhängig (ContrastText/-Muted): helle Kachel → schwarze Schrift,
 *                      dunkle (z.B. DarkRed) → weiße Schrift. Uhrzeit-Spalte bleibt weiß/schwarz.
 *   2.6.0  2026-06-21  Terminliste optisch an nativen Outlook-Kalender angeglichen:
 *                      Zeilen-Hintergrund kräftiger (Lighten 0.72 → 0.50). Fonts der
 *                      Terminliste kompakter — Uhrzeit 8.0→7.5, Ort 8.0→7.0, Titel 8.5→8.0;
 *                      Datums-Header über eigene _fontListHdr/_fontListDay (8.0 bold / 7.5)
 *                      damit der Monatskalender oben unverändert bleibt.
 *   2.5.1  2026-06-21  Fix Flackern beim Refresh: WS_EX_COMPOSITED auf eigener
 *                      CompositedFlowPanel-Subklasse (inneres Listen-Panel) statt auf dem
 *                      UserControl — Off-Screen-Puffer für alle Termin-Kindcontrols.
 *                      WS_EX_COMPOSITED auf dem COM-gehosteten UserControl brach das
 *                      VSTO-TaskPane-Hosting (CreateTaskPane → E_FAIL).
 *   2.4.1  2026-06-18  Fix: leerer Platzhalter in Uhrzeit-Spalte (Location-Zeile) bekommt
 *                      Dock=Fill, sonst scheint rowBg im unteren Strich durch (nicht weiß).
 *   2.4.0  2026-06-18  Termin-Zeilen-Hintergrund = aufgehellte Kategoriefarbe
 *                      (Lighten-Helper, amount 0.72). Termine ohne Kategorie bleiben
 *                      neutral weiß. Balken behält volle Farbe.
 *   2.3.0  2026-06-18  Terminliste-Hintergrund über _listBg steuerbar (aktuell Darken 1.0 =
 *                      SystemColors.Window). Kategorie-Balken unverändert.
 *   2.2.0  2026-05-19  Kalender-Controls einmal erstellen (InitCalendarControls), danach
 *                      nur noch Properties updaten — kein GDI-Handle-Create/Destroy mehr
 *                      pro Rebuild (~55 Controls). BuildCalendar() ist jetzt reine
 *                      Property-Update-Schleife ohne Layout-Overhead.
 *   2.1.0  2026-05-19  Appointment-Cache: COM-Abruf nur bei Monatswechsel oder expliziter
 *                      Invalidierung — Tages-Klicks ohne Outlook-Roundtrip. BuildCalendar()
 *                      nur wenn Monat wechselt oder Cache neu geladen wurde. Neu:
 *                      InvalidateAndRefresh() für externe Trigger (ItemAdd/Change/Remove,
 *                      Sleep/Wake, Tageswechsel).
 *   2.0.0  2026-05-19  Task-Panel + alle CFG_-Konstanten entfernt; Font-Cache statt
 *                      GDI-Leak per Rebuild; DASL-Filter locale-fix (MM/dd/yyyy invariant);
 *                      toten tint-Parameter entfernt; BuildGroupHeader ohne §-Hack (Tuple);
 *                      BuildItemsPanel direkt auf List<AppointmentItem> getypt;
 *                      SplitContainer + Splitter-Persistenz entfernt.
 *   1.3.3  2026-05-19  CalDay_DblClick: neuen Termin für angeklickten Tag anlegen.
 *   1.3.2  2026-05-19  200ms-Timer nach CurrentFolder-Switch für DblClick.
 *   1.3.1  2026-05-19  Click-Timer verhindert dass Rebuild den DoubleClick verschluckt.
 *   1.3.0  2026-05-19  "Heute"-Button (⌂) in Navigationszeile.
 *   1.2.0  2026-05-05  COL_BAR von 7 auf 10 px erhöht.
 *   1.1.0  2026-05-03  Build-first-then-swap im Kalender.
 *   1.0.0  2026-04-24  Initial release.
 */
using OutlookM365TodoAddIn.Forms;
using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Drawing;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using System.Xml.Linq;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookM365TodoAddIn
{
    public partial class AppointmentsControl : UserControl
    {
        // ══════════════════════════════════════════════════════════════════
        // Felder
        // ══════════════════════════════════════════════════════════════════

        private DateTime                   _selectedDate    = DateTime.Today;
        private DateTime                   _calendarMonth;
        private FlowLayoutPanel            _flpAppointments;
        private System.Windows.Forms.Timer _resizeTimer;
        private System.Windows.Forms.Timer _dayChangeTimer;
        private DateTime                   _lastKnownDate   = DateTime.Today;
        private ToolTip                    _listToolTip;   // Terminliste — wird bei jedem Neuaufbau geleert
        private Outlook.AppointmentItem    _contextMenuAppt = null;
        private Outlook.AppointmentItem    _openAppt        = null;   // Termin, den OpenAppt gerade (ggf. in einem Dialog) benutzt
        private readonly List<Outlook.AppointmentItem> _deferredRelease = new List<Outlook.AppointmentItem>();   // abgelöst, aber noch in Gebrauch
        private System.Windows.Forms.Timer _clickTimer;
        private DateTime                   _pendingClickDate;

        // Kalender-Control-Cache — einmal erstellt, danach nur Properties updaten
        private Label  _calMonthLbl;
        private Button _calNavHome;
        private Label[] _calKWLabels;   // [0]="KW"-Header, [1..6]=Wochennummer-Rows
        private Label[] _calDayCells;   // [0..41] = 6 Wochen × 7 Tage, row-major

        // Appointment-Cache — COM-Abruf nur bei Monatswechsel oder expliziter Invalidierung
        private List<ApptInfo>                _cachedAppts   = null;
        private int                           _cacheYear     = -1;
        private int                           _cacheMonth    = -1;
        private DateTime                      _calendarBuilt = DateTime.MinValue;
        private DateTime                      _calendarSelBuilt = DateTime.MinValue;   // Auswahl beim letzten BuildCalendar

        // Kategorien (Name → Hauptkategorie, null = unbekannt); Leerung bei jedem Laden
        private readonly Dictionary<string, CategoryInfo> _categoryCache
            = new Dictionary<string, CategoryInfo>(StringComparer.OrdinalIgnoreCase);
        private bool _firstLoadLogged = false;     // Erstladung wird immer protokolliert

        private const int RANGE_PAD_DAYS = 31;     // so viele Tage vor/nach dem Zeitraum mitladen (hineinreichende Termine)
        private const int GRID_LEAD_DAYS = 6;      // so viele Tage kann das Monatsraster vor dem Monatsersten beginnen
        private const int SLOW_LOG_MS    = 1000;   // Abläufe über dieser Dauer werden protokolliert

        // Laufzeitmessung: true = jeder Aufbau wird mit Teilzeiten protokolliert (Testbuild).
        internal static readonly bool PERF_TRACE = false;
        private string _trigger = "Start";         // Auslöser des nächsten Aufbaus (fürs Log)

        // Versions-Anzeige rechts unten im Terminbereich
        private Label _lblVersion;

        // Trennlinie zwischen Monatskalender und Terminliste (px)
        private const int SEP_ABOVE = 16;          // Abstand Kalender → Linie
        private const int SEP_BELOW = 16;          // Abstand Linie → erster Listeneintrag
        private const int SEP_INSET = 4;           // Einzug der Linie links/rechts
        // War 30: bei 8,5pt + 8px rechtem Innenabstand blieben nur ~1px Luft für zweistellige
        // Wochennummern ("88" ≈ 21px bei Microsoft Sans Serif) → Label brach einzelne Ziffern
        // um und lief dadurch optisch in die Nachbarzeilen hinein (Bug vom 2026-12-13).
        private const int KW_COL_WIDTH = 36;       // Breite KW-Spalte (Tabelle + "<"-Button)
        private static readonly Color _sepColor = Color.Black;

        // Abstand Datums-Text → erster Termin des Tages (px)
        private const int HDR_ITEM_GAP = 7;

        // Mindesthöhe eines einzeiligen Termins = Höhe des Farbbalkens (px)
        private const int BAR_MIN_H = 26;

        // Spaltenbreiten (px)
        private const int COL_TIME = 65;
        private const int COL_BAR  = 9;

        // Freigehaltener Streifen am unteren Rand des Terminbereichs (px); enthält das Versions-Label
        private const int STATUSBAR_H = 49;

        // Font-Cache — einmal erstellt, wiederverwendet; Dispose via DisposeCachedFonts()
        private Font _fontBold;    // 8.5pt Bold    — Nav-Buttons, Tages-Header, fette Kalendertage
        private Font _fontHdr;     // 8.5pt Regular — Wochentag-Spaltenköpfe im Kalender (Segoe UI Web)
        private Font _fontDay;     // 8.5pt Regular — normale Kalendertage + Wochentag-Label
        private Font _fontKW;      // 7.5pt Regular — Kalenderwochen-Zahlen
        private Font _fontSmall;   // 8.0pt Regular — Terminuhrzeit
        private Font _fontItalic;  // 6.5pt Italic  — Terminort
        private Font _fontEmoji;   // Segoe UI Emoji 7.5pt Regular — Terminbetreff (Emoji-fähig)
        private Font _fontListHdr; // 8.5pt Regular — Datums-Header der Terminliste ("Heute"/Wochentag/Datum)

        // Hintergrund der Terminliste — zentraler Knopf für die Listenfarbe
        private static readonly Color _paneBg = SystemColors.Window;               // Kalender + Liste
        private static readonly Color _listBg = _paneBg;
        private static readonly Color _barDefault = Color.FromArgb(0x19, 0x85, 0xD8);  // Balken ohne Kategorie (#1985D8)
        private static readonly Color _todayBg    = Color.FromArgb(0x00, 0x72, 0xC6);  // Heute im Monatskalender (#0072C6)

        // ══════════════════════════════════════════════════════════════════
        // Properties
        // ══════════════════════════════════════════════════════════════════

        public StringCollection Accounts { get; set; }

        public DateTime SelectedDate
        {
            get { return _selectedDate; }
            set { _selectedDate = value; _calendarMonth = new DateTime(value.Year, value.Month, 1); }
        }

        // ══════════════════════════════════════════════════════════════════
        // Konstruktor
        // ══════════════════════════════════════════════════════════════════

        public AppointmentsControl()
        {
            InitializeComponent();
            _calendarMonth = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);

            InitCachedFonts();
            BackColor               = _paneBg;
            panel1.BackColor        = _paneBg;
            panelCalendar.BackColor = _paneBg;
            InitCalendarControls();

            _flpAppointments = BuildFlowPanel();
            pnlAppointments.BackColor = _listBg;              // Container-Hintergrund (Leerraum unter Terminen)
            pnlAppointments.Controls.Add(_flpAppointments);

            // Versions-Label: rechts unten, direkt an der Unterkante des Terminbereichs
            _lblVersion = new Label
            {
                Text      = "v" + GetPublishVersion(),
                Font      = _fontKW,
                ForeColor = SystemColors.GrayText,
                BackColor = _listBg,
                AutoSize  = true,
                Margin    = new Padding(0)
            };
            pnlAppointments.Controls.Add(_lblVersion);
            _lblVersion.BringToFront();
            pnlAppointments.Resize += (s, e) => PositionVersionLabel();
            PositionVersionLabel();

            _listToolTip = new ToolTip { AutoPopDelay = 8000 };

            // Resize-Debounce: 300 ms nach letztem Resize neu aufbauen
            _resizeTimer       = new System.Windows.Forms.Timer { Interval = 300 };
            _resizeTimer.Tick += (s, e) => { _resizeTimer.Stop(); if (IsHandleCreated) SafeRetrieve("Größe"); };
            pnlAppointments.Resize += (s, e) => { _resizeTimer.Stop(); _resizeTimer.Start(); };

            // Alle 60 s auf Tageswechsel prüfen
            _dayChangeTimer       = new System.Windows.Forms.Timer { Interval = 60000 };
            _dayChangeTimer.Tick += (s, e) =>
            {
                if (DateTime.Today == _lastKnownDate) return;
                _lastKnownDate = DateTime.Today;
                _selectedDate  = DateTime.Today;
                _calendarMonth = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);
                if (IsHandleCreated) SafeInvalidateAndRefresh("Tageswechsel");
            };
            _dayChangeTimer.Start();

            // Click-Timer: SingleClick erst nach DoubleClickTime ausführen damit DblClick nicht verschluckt wird
            _clickTimer = new System.Windows.Forms.Timer
                { Interval = SystemInformation.DoubleClickTime + 50 };
            _clickTimer.Tick += (s, e) =>
            {
                _clickTimer.Stop();
                _selectedDate = _pendingClickDate;
                if (_pendingClickDate.Month != _calendarMonth.Month ||
                    _pendingClickDate.Year  != _calendarMonth.Year)
                    _calendarMonth = new DateTime(_pendingClickDate.Year, _pendingClickDate.Month, 1);
                SafeRetrieve("Klick Tag");
            };

            Accounts = Properties.Settings.Default.Accounts;
        }

        // Erstladung absichern: der Resize-Debounce-Timer lädt die Termine. Kommt nach dem Anlegen des
        // Task Panes kein Resize mehr, bliebe die Liste bis zum nächsten Refresh leer.
        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (_resizeTimer != null) { _resizeTimer.Stop(); _resizeTimer.Start(); }
        }

        private void InitCachedFonts()
        {
            var ff    = Font.FontFamily;
            var ffCal = GetCalendarFontFamily();     // Monatskalender: Schrift wie Outlook-Datumsnavigator
            var ffCalLight = GetCalendarFontFamilyLight(); // normale (nicht-fette) Tageszahlen: eine Spur leichter als Regular, wie nativ
            _fontBold   = new Font(ffCal, 9.5f, FontStyle.Bold);
            _fontHdr    = new Font(ffCal, 9.5f, FontStyle.Regular);
            _fontDay    = new Font(ffCalLight, 9.5f, FontStyle.Regular);
            _fontKW     = new Font(ff, 8.5f, FontStyle.Regular);
            _fontSmall  = new Font(ff, 8.0f, FontStyle.Regular);
            _fontItalic = new Font(ff, 6.5f, FontStyle.Italic);
            _fontEmoji  = new Font("Segoe UI Emoji", 7.5f, FontStyle.Regular);
            _fontListHdr = new Font(ff, 8.5f, FontStyle.Regular);
        }

        // "Segoe UI Variable Text" (Schrift des Datumsnavigators im neuen Outlook) wenn installiert,
        // sonst "Segoe UI". "Segoe UI Web (West European)" gibt es nicht mehr — frühere Zielschrift,
        // auf diesem Rechner nicht installiert, Fallback griff lautlos auf "Segoe UI" zurück.
        private static FontFamily GetCalendarFontFamily()
        {
            try
            {
                using (var installed = new InstalledFontCollection())
                    foreach (var f in installed.Families)
                        if (string.Equals(f.Name, "Segoe UI Variable Text", StringComparison.OrdinalIgnoreCase))
                            return new FontFamily(f.Name);
            }
            catch { /* Fallback unten */ }
            return new FontFamily("Segoe UI");
        }

        // "Segoe UI Variable Text Light" für normale (nicht-fette) Tageszahlen — nativ wirken diese
        // eine Spur leichter als klassisches Segoe-UI-Regular. Fällt auf GetCalendarFontFamily()
        // zurück, falls die Light-Variante auf diesem Rechner fehlt.
        private static FontFamily GetCalendarFontFamilyLight()
        {
            try
            {
                using (var installed = new InstalledFontCollection())
                    foreach (var f in installed.Families)
                        if (string.Equals(f.Name, "Segoe UI Variable Text Light", StringComparison.OrdinalIgnoreCase))
                            return new FontFamily(f.Name);
            }
            catch { /* Fallback unten */ }
            return GetCalendarFontFamily();
        }

        internal void DisposeCachedFonts()
        {
            _fontBold?.Dispose();   _fontBold   = null;
            _fontHdr?.Dispose();    _fontHdr    = null;
            _fontDay?.Dispose();    _fontDay    = null;
            _fontKW?.Dispose();     _fontKW     = null;
            _fontSmall?.Dispose();  _fontSmall  = null;
            _fontItalic?.Dispose(); _fontItalic = null;
            _fontEmoji?.Dispose();  _fontEmoji  = null;
            _fontListHdr?.Dispose(); _fontListHdr = null;
        }

        // Timer, ToolTips und gecachte COM-Objekte entsorgen (Aufruf aus Dispose im Designer-Teil).
        internal void DisposeTimersAndToolTips()
        {
            if (_cachedAppts != null)
            {
                var cached = _cachedAppts;
                _cachedAppts     = null;
                _contextMenuAppt = null;
                _openAppt        = null;
                ComUtil.ReleaseAll(cached.Select(c => c.Item));
            }
            if (_deferredRelease.Count > 0)
            {
                var deferred = _deferredRelease.ToList();
                _deferredRelease.Clear();
                _contextMenuAppt = null;
                _openAppt        = null;
                ComUtil.ReleaseAll(deferred);
            }
            if (_resizeTimer    != null) { _resizeTimer.Stop();    _resizeTimer.Dispose();    _resizeTimer    = null; }
            if (_dayChangeTimer != null) { _dayChangeTimer.Stop(); _dayChangeTimer.Dispose(); _dayChangeTimer = null; }
            if (_clickTimer     != null) { _clickTimer.Stop();     _clickTimer.Dispose();     _clickTimer     = null; }
            _listToolTip?.Dispose(); _listToolTip = null;
        }

        // FlowLayoutPanel mit WS_EX_COMPOSITED (0x02000000): das Panel inkl. aller Termin-
        // Kindcontrols wird off-screen gepuffert und in einem Rutsch geblittet — verhindert
        // das Flackern beim kompletten Neuaufbau der Liste (Clear/Dispose/Re-Add).
        // Bewusst auf diesem inneren Panel statt auf dem UserControl: WS_EX_COMPOSITED auf
        // dem COM-gehosteten UserControl bricht das VSTO-TaskPane-Hosting (CreateTaskPane → E_FAIL).
        private sealed class CompositedFlowPanel : FlowLayoutPanel
        {
            protected override CreateParams CreateParams
            {
                get
                {
                    var cp = base.CreateParams;
                    cp.ExStyle |= 0x02000000;
                    return cp;
                }
            }
        }

        // Tageszelle mit abgerundeten Ecken für Heute/Auswahl (wie der native Fluent-Datumsnavigator),
        // statt der eckigen BackColor-Füllung eines normalen Label. Unmarkierte Tage (BackColor ==
        // _paneBg) bleiben eckig/unverändert — gerundet wird nur, wenn eine Akzentfarbe gesetzt ist.
        private sealed class RoundedLabel : Label
        {
            private const int CORNER_RADIUS = 4;

            protected override void OnPaintBackground(PaintEventArgs e)
            {
                var g = e.Graphics;
                using (var baseBrush = new SolidBrush(_paneBg))
                    g.FillRectangle(baseBrush, ClientRectangle);

                if (BackColor == _paneBg) return;

                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                var rect = new Rectangle(0, 0, Width - 1, Height - 1);
                using (var path = RoundedRectPath(rect, CORNER_RADIUS))
                using (var brush = new SolidBrush(BackColor))
                    g.FillPath(brush, path);
            }

            private static System.Drawing.Drawing2D.GraphicsPath RoundedRectPath(Rectangle r, int radius)
            {
                int d = radius * 2;
                var path = new System.Drawing.Drawing2D.GraphicsPath();
                path.AddArc(r.X, r.Y, d, d, 180, 90);
                path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
                path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
                path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
                path.CloseFigure();
                return path;
            }
        }

        // ClickOnce-Version aus dem Application-Manifest neben der installierten DLL.
        // CodeBase statt Location: VSTO lädt eine Shadow-Copy ohne Manifest daneben.
        private static string GetPublishVersion()
        {
            var asm = Assembly.GetExecutingAssembly();
            try
            {
                string dll      = new Uri(asm.CodeBase).LocalPath;
                string manifest = dll + ".manifest";
                if (File.Exists(manifest))
                {
                    XNamespace asmv1 = "urn:schemas-microsoft-com:asm.v1";
                    string v = XDocument.Load(manifest).Root?
                                   .Element(asmv1 + "assemblyIdentity")?
                                   .Attribute("version")?.Value;
                    if (!string.IsNullOrEmpty(v)) return v;
                }
            }
            catch { /* Fallback unten */ }
            return asm.GetName().Version.ToString();
        }

        private void PositionVersionLabel()
        {
            int y = pnlAppointments.ClientSize.Height - _lblVersion.Height;
            int x = pnlAppointments.ClientSize.Width  - _lblVersion.Width - 4;
            _lblVersion.Location = new Point(Math.Max(x, 0), Math.Max(y, 0));
        }

        private static FlowLayoutPanel BuildFlowPanel()
        {
            return new CompositedFlowPanel
            {
                FlowDirection = FlowDirection.TopDown,
                WrapContents  = false,
                AutoSize      = true,
                AutoSizeMode  = AutoSizeMode.GrowAndShrink,
                Padding       = new Padding(0),
                Margin        = new Padding(0),
                BackColor     = _listBg
            };
        }

        // ══════════════════════════════════════════════════════════════════
        // Laden / Cache-Steuerung
        // ══════════════════════════════════════════════════════════════════

        // Fehler-Log: %TEMP%\OutlookM365TodoAddIn.log (anhängen; Fehler beim Schreiben ignorieren).
        // Geschrieben wird bei Exceptions, bei Abläufen über SLOW_LOG_MS und (PERF_TRACE) Messzeilen.
        private const int MAX_ITEMS_PER_QUERY = 5000;
        internal static void Log(string where, Exception ex = null)
        {
            try
            {
                File.AppendAllText(
                    Path.Combine(Path.GetTempPath(), "OutlookM365TodoAddIn.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture)
                        + "  " + where + (ex != null ? "  " + ex.ToString() : "") + Environment.NewLine);
            }
            catch { /* Logging darf nie selbst einen Fehler auslösen */ }
        }

        // Messzeile ins Log, nur wenn PERF_TRACE aktiv ist.
        internal static void Perf(string msg)
        {
            if (PERF_TRACE) Log("PERF " + msg);
        }

        // Für UI-Callbacks (Timer, Klicks): ein COM-Fehler darf nicht als unbehandelte
        // Exception in der Outlook-Message-Loop landen. ThisAddIn (Resume-Retry) ruft
        // InvalidateAndRefresh() direkt auf und fängt Fehler selbst.
        private void SafeRetrieve(string trigger)
        {
            _trigger = trigger;
            try { RetrieveAppointments(); }
            catch (Exception ex) { Log("SafeRetrieve", ex); }
        }

        // Für externe Trigger (ItemAdd/Change/Remove, Sleep/Wake, Tageswechsel):
        // Cache löschen und komplett neu laden.
        public void InvalidateAndRefresh() { InvalidateAndRefresh("Refresh"); }

        internal void InvalidateAndRefresh(string trigger)
        {
            _trigger       = trigger;
            // Cache nur als veraltet markieren (_cacheYear = -1): RetrieveAppointments tauscht ihn aus und
            // gibt den alten erst frei, nachdem die Liste neu aufgebaut ist.
            _cacheYear     = -1;
            _cacheMonth    = -1;
            _calendarBuilt = DateTime.MinValue;
            RetrieveAppointments();
        }

        // ══════════════════════════════════════════════════════════════════
        // KALENDER — einmalige Initialisierung + schneller Property-Update
        // ══════════════════════════════════════════════════════════════════

        // Alle Controls einmal erstellen und in panelCalendar einhängen.
        // BuildCalendar() aktualisiert danach nur noch Properties — kein GDI-Overhead.
        private void InitCalendarControls()
        {
            int rowH    = _fontDay.Height + 13;     // Tageszeilen
            int navH    = _fontBold.Height + 6;     // Navigationszeile: Monat + Pfeile
            int hdrRowH = _fontHdr.Height + 4;      // Zeile 0 der Tabelle: Wochentag-Köpfe

            // Navigationszeile als eigenes Panel (Dock=Top) statt Tabellenzeile: nur so lässt sich
            // der Monatstitel exakt mittig zwischen "<" und ">" zentrieren (Dock=Fill zwischen zwei
            // Dock=Left/Right-Buttons), unabhängig vom Home-Symbol, das als schwebendes Control
            // darüber liegt, statt eine eigene Spalte zu belegen (vgl. nativer Outlook-Datumsnavigator,
            // der kein Home-Symbol hat und den Titel über die volle Breite zentriert).
            var navRow = new Panel { Dock = DockStyle.Top, Height = navH, BackColor = _paneBg, Margin = new Padding(0) };

            _calMonthLbl = new Label { Font = _fontBold, TextAlign = ContentAlignment.MiddleCenter, Dock = DockStyle.Fill, Margin = new Padding(0) };
            navRow.Controls.Add(_calMonthLbl);

            var btnPrev = CalNavBtn("<", () => NavigateMonth(-1));
            btnPrev.Dock  = DockStyle.Left;
            btnPrev.Width = KW_COL_WIDTH;              // wie KW-Spalte (Spalte 0 der Tabelle)
            navRow.Controls.Add(btnPrev);

            var btnNext = CalNavBtn(">", () => NavigateMonth(1));
            btnNext.Dock  = DockStyle.Right;
            btnNext.Width = 40;                      // Startwert, Resize-Handler unten korrigiert auf Tagesspaltenbreite
            navRow.Controls.Add(btnNext);

            _calNavHome = CalNavBtn("⌂", () => { _selectedDate = DateTime.Today; _calendarMonth = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1); SafeRetrieve("Heute"); });
            _calNavHome.Dock = DockStyle.None;
            _calNavHome.Size = new Size(20, navH);
            navRow.Controls.Add(_calNavHome);         // zuletzt hinzugefügt: schwebt über _calMonthLbl

            // ">"-Button + Home-Symbol müssen über der "SO"-Spalte bzw. links davon bleiben — deren
            // Breite hängt von der tatsächlichen (prozentualen) Tagesspaltenbreite der Haupttabelle ab,
            // die sich mit der Breite des Kalenderbereichs mitverändert. Bei jeder Größenänderung neu
            // berechnen, Werte beim Einrichten einmal direkt anwenden.
            EventHandler layoutNavRow = (s, e) =>
            {
                int dayW = Math.Max(20, (navRow.ClientSize.Width - btnPrev.Width) / 7);
                btnNext.Width    = dayW;
                _calNavHome.Left = navRow.ClientSize.Width - dayW - _calNavHome.Width - 2;
                _calNavHome.Top  = (navRow.ClientSize.Height - _calNavHome.Height) / 2;
            };
            navRow.Resize += layoutNavRow;
            layoutNavRow(navRow, EventArgs.Empty);

            var tbl = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, ColumnCount = 8, RowCount = 7,
                Padding = new Padding(2), Margin = new Padding(0),
                CellBorderStyle = TableLayoutPanelCellBorderStyle.None
            };
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, KW_COL_WIDTH));
            for (int i = 0; i < 7; i++)
                tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f / 7));
            tbl.RowStyles.Add(new RowStyle(SizeType.Absolute, hdrRowH));
            for (int r = 1; r < 7; r++)
                tbl.RowStyles.Add(new RowStyle(SizeType.Absolute, rowH));

            // Zeile 0: KW-Header + Tagesnamen
            _calKWLabels = new Label[7];
            _calKWLabels[0] = CalKWLbl("#");
            tbl.Controls.Add(_calKWLabels[0], 0, 0);
            string[] dn = { "MO", "DI", "MI", "DO", "FR", "SA", "SO" };
            for (int d = 0; d < 7; d++)
                tbl.Controls.Add(CalLbl(dn[d], _fontHdr, SystemColors.ControlText), d + 1, 0);

            // Zeilen 1–6: KW-Labels + Tageszellen (werden in BuildCalendar() nur noch upgedated)
            _calDayCells = new Label[42];
            for (int row = 0; row < 6; row++)
            {
                _calKWLabels[row + 1] = CalKWLbl("");
                tbl.Controls.Add(_calKWLabels[row + 1], 0, row + 1);
                for (int col = 0; col < 7; col++)
                {
                    var lbl = new RoundedLabel
                    {
                        TextAlign = ContentAlignment.MiddleCenter,
                        Dock = DockStyle.Fill, Cursor = Cursors.Hand,
                        Margin = new Padding(0), Font = _fontDay
                    };
                    lbl.Click       += CalDay_Click;
                    lbl.DoubleClick += CalDay_DblClick;
                    _calDayCells[row * 7 + col] = lbl;
                    tbl.Controls.Add(lbl, col + 1, row + 1);
                }
            }

            // Trennlinie unten im Kalenderbereich (Dock=Bottom). Reihenfolge: tbl (Fill) zuerst
            // hinzufügen, navRow (Top) und sep (Bottom) danach — höherer Index wird zuerst gedockt
            // und beansprucht seinen Rand, tbl füllt den verbleibenden mittleren Bereich.
            var sep = new Panel
            {
                Dock      = DockStyle.Bottom,
                Height    = SEP_ABOVE + 1 + SEP_BELOW,
                BackColor = _paneBg,
                Margin    = new Padding(0)
            };
            sep.Paint += (s, pe) =>
            {
                var c = (Control)s;
                using (var pen = new Pen(_sepColor))
                    pe.Graphics.DrawLine(pen, SEP_INSET, SEP_ABOVE, c.ClientSize.Width - 1 - SEP_INSET, SEP_ABOVE);
            };
            sep.Resize += (s, e) => ((Control)s).Invalidate();

            panelCalendar.SuspendLayout();
            panelCalendar.Height = navH + hdrRowH + 6 * rowH + 4 + sep.Height;
            panelCalendar.Controls.Add(tbl);
            panelCalendar.Controls.Add(navRow);
            panelCalendar.Controls.Add(sep);
            panelCalendar.ResumeLayout();
        }

        // Monat vor/zurück: Kalender und Terminliste gemeinsam umschalten.
        // Auswahl = Monatserster; im aktuellen Monat = heute (dann blendet die Liste Vergangenes aus).
        private void NavigateMonth(int delta)
        {
            _calendarMonth = _calendarMonth.AddMonths(delta);
            DateTime today = DateTime.Today;
            _selectedDate  = (_calendarMonth.Year == today.Year && _calendarMonth.Month == today.Month)
                             ? today : _calendarMonth;
            SafeRetrieve(delta < 0 ? "Monat zurück" : "Monat vor");
        }

        // Nur Property-Updates — kein Control-Create, kein Dispose, kein Layout-Overhead.
        private void BuildCalendar()
        {
            _calMonthLbl.Text     = _calendarMonth.ToString("MMMM yyyy");
            _calNavHome.ForeColor = (_calendarMonth.Year  == DateTime.Today.Year &&
                                     _calendarMonth.Month == DateTime.Today.Month)
                                    ? Color.SteelBlue : SystemColors.ControlText;

            int dow = (int)_calendarMonth.DayOfWeek;
            DateTime ws = _calendarMonth.AddDays((dow == 0) ? -6 : -(dow - 1));
            var bold = GetBoldDates(ws);           // aus dem Termin-Cache, kein COM-Zugriff

            for (int row = 0; row < 6; row++)
            {
                _calKWLabels[row + 1].Text = GetWeekNumber(ws).ToString();
                for (int col = 0; col < 7; col++)
                {
                    DateTime cd  = ws.AddDays(col);
                    bool isCur   = cd.Month == _calendarMonth.Month;
                    bool isToday = cd.Date  == DateTime.Today;
                    bool isSel   = cd.Date  == _selectedDate.Date;
                    bool isBold  = bold.Contains(cd.Date);

                    var lbl       = _calDayCells[row * 7 + col];
                    lbl.Text      = cd.Day.ToString();
                    lbl.Tag       = cd;
                    lbl.Font      = isBold ? _fontBold : _fontDay;
                    // Heute hat Vorrang (immer blau wie in Outlook); andere ausgewählte Tage hellblau
                    lbl.BackColor = isToday ? _todayBg        :
                                    isSel   ? Color.LightBlue : _paneBg;
                    lbl.ForeColor = isToday ? Color.White      :
                                    isSel   ? Color.DarkBlue   :
                                    !isCur  ? Color.DarkGray   : SystemColors.WindowText;
                }
                ws = ws.AddDays(7);
            }
        }

        // Belegte Tage für das 6-Wochen-Raster ab gridStart (mehrtägige Termine: jeder Tag).
        // Quelle ist der Termin-Cache: Kalender und Auswahl zeigen immer denselben Monat, und der Cache
        // reicht vom Rasteranfang minus RANGE_PAD_DAYS bis über das Rasterende hinaus.
        private HashSet<DateTime> GetBoldDates(DateTime gridStart)
        {
            var bold = new HashSet<DateTime>();
            if (_cachedAppts == null) return bold;
            DateTime gridEnd = gridStart.AddDays(41);

            foreach (var a in _cachedAppts)
            {
                DateTime first = a.Start.Date;
                // Ende exakt um Mitternacht (ganztägig o. Ä.) gehört nicht mehr zum Folgetag
                DateTime last  = (a.End > a.Start && a.End.TimeOfDay == TimeSpan.Zero)
                                 ? a.End.Date.AddDays(-1) : a.End.Date;
                if (last < first) last = first;
                if (first < gridStart) first = gridStart;
                if (last  > gridEnd)   last  = gridEnd;
                for (DateTime d = first; d <= last; d = d.AddDays(1))
                    bold.Add(d);
            }
            return bold;
        }

        private Button CalNavBtn(string text, Action onClick)
        {
            var b = new Button
            {
                Text      = text,
                FlatStyle = FlatStyle.Flat,
                Dock      = DockStyle.Fill,
                Font      = _fontBold,
                Cursor    = Cursors.Hand,
                Margin    = new Padding(0),
                BackColor = _paneBg,
                ForeColor = SystemColors.ControlText
            };
            b.FlatAppearance.BorderSize = 0;
            b.Click += (s, e) => onClick();
            return b;
        }

        private static Label CalLbl(string text, Font font, Color fore)
            => new Label
            {
                Text      = text,
                TextAlign = ContentAlignment.MiddleCenter,
                Dock      = DockStyle.Fill,
                Font      = font,
                ForeColor = fore,
                Margin    = new Padding(0)
            };

        private Label CalKWLbl(string text)
        {
            var lbl = new Label
            {
                Text      = text,
                TextAlign = ContentAlignment.MiddleCenter,
                Dock      = DockStyle.Fill,
                Font      = _fontKW,
                ForeColor = SystemColors.ControlText,
                Margin    = new Padding(0),
                // Rechts auffüllen: zentrierter Text rutscht dadurch von der Trennlinie weg nach links,
                // wie im nativen Outlook-Datumsnavigator (dort deutlicher Abstand Zahl → Trennlinie).
                Padding   = new Padding(0, 0, 6, 0),
                // Sicherheitsnetz: Label würde bei zu wenig Breite sonst Ziffer für Ziffer umbrechen
                // und optisch in die Nachbarzeile hineinlaufen (siehe KW_COL_WIDTH) — AutoEllipsis
                // erzwingt stattdessen eine einzelne Zeile (nötigenfalls mit "…" gekürzt).
                AutoEllipsis = true
            };
            lbl.Paint += (s, pe) =>
            {
                var c = (Control)s;
                using (var pen = new Pen(Color.LightGray))
                    pe.Graphics.DrawLine(pen, c.Width - 1, 2, c.Width - 1, c.Height - 3);
            };
            return lbl;
        }

        private static int GetWeekNumber(DateTime date)
            => CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(
                   date.AddDays(3), CalendarWeekRule.FirstFourDayWeek, DayOfWeek.Monday);

        private void CalDay_Click(object sender, EventArgs e)
        {
            if (!(sender is Label l) || !(l.Tag is DateTime d)) return;
            _pendingClickDate = d;
            _clickTimer.Stop();
            _clickTimer.Start();
        }

        private void CalDay_DblClick(object sender, EventArgs e)
        {
            _clickTimer.Stop();
            if (!(sender is Label l) || !(l.Tag is DateTime d)) return;
            try
            {
                var appt = Globals.ThisAddIn.Application
                               .CreateItem(Outlook.OlItemType.olAppointmentItem)
                               as Outlook.AppointmentItem;
                appt.Start = d.Date.AddHours(DateTime.Now.Hour).AddMinutes(DateTime.Now.Minute);
                appt.End   = appt.Start.AddHours(1);
                appt.Display(true);
                SafeInvalidateAndRefresh("nach Dialog");
            }
            catch (Exception ex)
            {
                MessageBox.Show("DblClick: " + ex.Message, "AddIn-Fehler");
            }
        }

        // ══════════════════════════════════════════════════════════════════
        // TERMINE — Datenabruf
        // ══════════════════════════════════════════════════════════════════

        private void RetrieveAppointments()
        {
            // COM-Roundtrip nur wenn Cache leer oder anderer Monat gewählt
            var swTotal = System.Diagnostics.Stopwatch.StartNew();
            long tLoad = 0, tSort = 0, tCal = 0, tFilter = 0, tList = 0;
            bool cacheStale = _cachedAppts == null
                              || _cacheYear  != _selectedDate.Year
                              || _cacheMonth != _selectedDate.Month;

            List<ApptInfo> replaced = null;   // abgelöster Cache — wird nach dem Listenaufbau freigegeben
            if (cacheStale)
            {
                var appts = new List<ApptInfo>();
                _categoryCache.Clear();
                foreach (Outlook.Store store in Globals.ThisAddIn.Application.Session.Stores)
                {
                    Outlook.Folder cal = null;
                    try
                    {
                        if (!(Accounts == null || Accounts.Count == 0 || Accounts.Contains(store.DisplayName))) continue;
                        cal = store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar) as Outlook.Folder;
                        AddApptInfos(appts, RetrieveAppointmentsForFolder(cal));
                    }
                    catch (Exception ex) { Log("RetrieveAppointments: Store übersprungen", ex); }
                    finally
                    {
                        ComUtil.Release(cal);
                        ComUtil.Release(store);
                    }
                }

                tLoad = swTotal.ElapsedMilliseconds;
                appts.Sort(CompareAppointments);
                tSort = swTotal.ElapsedMilliseconds - tLoad;
                replaced     = _cachedAppts;
                _cachedAppts = appts;
                _cacheYear   = _selectedDate.Year;
                _cacheMonth  = _selectedDate.Month;
            }

            // Kalender nur neu aufbauen wenn Monat wechselt oder frische Daten vorliegen
            long t0 = swTotal.ElapsedMilliseconds;
            if (cacheStale || _calendarBuilt != _calendarMonth || _calendarSelBuilt != _selectedDate.Date)
            {
                BuildCalendar();
                _calendarBuilt    = _calendarMonth;
                _calendarSelBuilt = _selectedDate.Date;
            }
            tCal = swTotal.ElapsedMilliseconds - t0;

            DateTime start  = _selectedDate.Date;
            // Heute: vergangene Termine ausblenden sobald End < jetzt; andere Tage: ab Tagesbeginn
            DateTime cutoff = (start == DateTime.Today) ? DateTime.Now : start;

            // End > cutoff: ein Termin, der exakt am Stichzeitpunkt endet (z. B. ganztägig am Vortag),
            // gehört nicht mehr dazu; Start >= cutoff deckt Termine ohne Dauer ab.
            t0 = swTotal.ElapsedMilliseconds;
            var visible = _cachedAppts.Where(a => (a.End > cutoff || a.Start >= cutoff) && a.Start <= start.AddDays(90))
                                      .ToList();
            tFilter = swTotal.ElapsedMilliseconds - t0;
            t0 = swTotal.ElapsedMilliseconds;
            int shown = BuildItemsPanel(visible);
            tList = swTotal.ElapsedMilliseconds - t0;
            if (replaced != null)
            {
                // Die alten Zeilen sind entsorgt (BuildItemsPanel) — jetzt kann der alte Cache freigegeben werden.
                // Termine, die ein offenes Kontextmenü/Dialog noch braucht, bleiben bis dahin am Leben.
                ReleaseReplaced(replaced);
            }
            string timing = "[" + _trigger + "] " + (cacheStale ? "laden=" + tLoad + "ms sortieren=" + tSort + "ms " : "Cache ")
                 + "kalender=" + tCal + "ms filter=" + tFilter + "ms liste=" + tList + "ms gesamt="
                 + swTotal.ElapsedMilliseconds + "ms | Cache=" + _cachedAppts.Count + " gefiltert=" + visible.Count
                 + " angezeigt=" + shown;
            if (!_firstLoadLogged)
            {
                _firstLoadLogged = true;
                Log("Erstladung " + timing);
            }
            else if (swTotal.ElapsedMilliseconds > SLOW_LOG_MS) Log("RetrieveAppointments " + timing);
            else Perf(timing);
        }

        private List<Outlook.AppointmentItem> RetrieveAppointmentsForFolder(Outlook.Folder cal)
        {
            // Monat der Auswahl + 90 Tage; Beginn RANGE_PAD_DAYS vor dem Monatsraster (GRID_LEAD_DAYS), damit
            // Termine, die davor anfangen und hineinreichen, enthalten sind (exakt gefiltert wird in RetrieveAppointments).
            var start = new DateTime(_selectedDate.Year, _selectedDate.Month, 1);
            return CollectAppointments(cal, start.AddDays(-GRID_LEAD_DAYS - RANGE_PAD_DAYS), start.AddMonths(1).AddDays(90));
        }

        // Start/End jedes Termins einmal lesen. Ein nicht lesbarer Termin wird protokolliert und ausgelassen.
        private static void AddApptInfos(List<ApptInfo> target, List<Outlook.AppointmentItem> items)
        {
            foreach (var item in items)
            {
                try { target.Add(new ApptInfo(item)); }
                catch (Exception ex)
                {
                    Log("AddApptInfos: Termin übersprungen", ex);
                    ComUtil.Release(item);
                }
            }
        }

        // Termine des Zeitraums einsammeln — ohne Eigenschaftszugriff während des Durchlaufs.
        // Liefert nie null. MAX_ITEMS_PER_QUERY sichert gegen endlose Serien ab.
        private List<Outlook.AppointmentItem> CollectAppointments(Outlook.Folder folder, DateTime start, DateTime end)
        {
            var list  = new List<Outlook.AppointmentItem>();
            var range = GetAppointmentsInRange(folder, start, end);
            if (range == null) return list;
            try
            {
                foreach (Outlook.AppointmentItem a in range)
                {
                    if (list.Count >= MAX_ITEMS_PER_QUERY)
                    {
                        Log("CollectAppointments: Abbruch bei " + MAX_ITEMS_PER_QUERY + " Items");
                        ComUtil.Release(a);   // nicht übernommen
                        break;
                    }
                    list.Add(a);
                }
            }
            finally { ComUtil.Release(range); }
            return list;
        }

        // Filtergrenzen so legen, dass der Tag >= 13 ist: dann ist "MM/dd/yyyy" eindeutig, egal ob
        // Outlook Tag/Monat oder Monat/Tag liest (Messung 30.11.2026: '11/01/2026' wurde als 11.01.
        // gelesen). Untere Grenze dafür nach hinten, obere nach vorn verschieben — nie nach innen.
        private static DateTime LowerFilterBound(DateTime d)
        {
            d = d.Date;
            return d.Day >= 13 ? d : new DateTime(d.Year, d.Month, 1).AddDays(-1);   // letzter Tag des Vormonats (28–31)
        }

        private static DateTime UpperFilterBound(DateTime d)
        {
            d = d.Date;
            return d.Day >= 13 ? d : new DateTime(d.Year, d.Month, 13);
        }

        // Termine (inkl. Serienelemente) mit Beginn >= start und Ende <= end; die Grenzen werden
        // über Lower-/UpperFilterBound nach außen gerundet. Filterform und Aufrufreihenfolge
        // unverändert seit 2.0.0 (auf diesem System erprobt).
        private Outlook.Items GetAppointmentsInRange(Outlook.Folder folder, DateTime start, DateTime end)
        {
            if (folder == null) return null;
            string f = "[Start] >= '" + LowerFilterBound(start).ToString("MM/dd/yyyy HH:mm", CultureInfo.InvariantCulture) + "'" +
                       " AND [End] <= '" + UpperFilterBound(end).ToString("MM/dd/yyyy HH:mm", CultureInfo.InvariantCulture) + "'";
            Outlook.Items i = null;
            try
            {
                i = folder.Items;
                i.IncludeRecurrences = true;
                i.Sort("[Start]", Type.Missing);
                // Count ist bei IncludeRecurrences undefiniert (liefert 2147483647) — nicht verwenden;
                // eine leere Ergebnismenge liefert im Durchlauf einfach keine Elemente.
                return i.Restrict(f);
            }
            catch (Exception ex) { Log("GetAppointmentsInRange: " + f, ex); return null; }
            finally { ComUtil.Release(i); }   // Restrict liefert eine eigene Items-Instanz
        }

        private static int CompareAppointments(ApptInfo x, ApptInfo y)
            => x.Start.CompareTo(y.Start);

        // ══════════════════════════════════════════════════════════════════
        // TERMINLISTE — Darstellung
        // ══════════════════════════════════════════════════════════════════

        private int BuildItemsPanel(List<ApptInfo> appts)
        {
            _flpAppointments.SuspendLayout();
            _listToolTip.RemoveAll();                 // Referenzen auf die alten Zeilen freigeben
            var old = _flpAppointments.Controls.Cast<Control>().ToList();
            _flpAppointments.Controls.Clear();
            foreach (var c in old) c.Dispose();

            if (appts.Count == 0) { _flpAppointments.ResumeLayout(); return 0; }

            // Unteren Streifen freihalten — dort sitzt das Versions-Label
            int panelH = pnlAppointments.ClientSize.Height - STATUSBAR_H;
            if (panelH <= 0) panelH = 400;
            int w = Math.Max(pnlAppointments.ClientSize.Width - 2, 100);

            int rowH     = _fontEmoji.Height + 1;
            int hdrH     = _fontListHdr.Height + HDR_ITEM_GAP;      // Datums-Text + Lücke bis zum Termin
            int spacerH  = 6;         // vertikaler Abstand zwischen Terminen innerhalb eines Tages
            int groupGap = 7;         // vertikale Lücke vor jedem neuen Tages-Header (außer dem ersten)
            int usedH    = 0;
            DateTime lastDate = DateTime.MinValue;
            int shown = 0;

            foreach (var appt in appts)
            {
                DateTime itemDate = appt.Start.Date;
                bool     hasLoc   = !string.IsNullOrEmpty(appt.Location);
                int      entRowH  = hasLoc ? rowH : Math.Max(rowH, BAR_MIN_H);   // Zeilenhöhe dieses Termins
                int      entryH   = (hasLoc ? 2 : 1) * entRowH;

                bool newDay = itemDate != lastDate;
                int gap     = (newDay && usedH > 0) ? groupGap : 0;
                int needed  = gap + (newDay ? hdrH : 0) + entryH + spacerH;
                if (usedH + needed > panelH) break;

                if (newDay)
                {
                    if (gap > 0)
                    {
                        _flpAppointments.Controls.Add(new Panel { Height = gap, Width = w, BackColor = _listBg, Margin = new Padding(0) });
                        usedH += gap;
                    }
                    lastDate = itemDate;
                    _flpAppointments.Controls.Add(BuildGroupHeader(FormatDateHeader(itemDate), w, hdrH));
                    usedH += hdrH;
                }

                _flpAppointments.Controls.Add(BuildAppointmentEntry(appt, w, entRowH));
                shown++;
                usedH += entryH;

                _flpAppointments.Controls.Add(new Panel { Height = spacerH, Width = w, BackColor = _listBg, Margin = new Padding(0) });
                usedH += spacerH;
            }

            _flpAppointments.ResumeLayout();
            return shown;
        }

        // ── Datum/Gruppen-Header ──────────────────────────────────────────

        // Heute/Gestern/Morgen benannt; sonst innerhalb dieser Woche der Wochentag,
        // außerhalb der Woche das Datum ohne Wochentag (wie nativer Outlook-Kalender).
        private string FormatDateHeader(DateTime date)
        {
            int diff = (int)(date.Date - DateTime.Today).TotalDays;
            if (diff == -1) return Constants.Yesterday;
            if (diff ==  0) return Constants.Today;
            if (diff ==  1) return Constants.Tomorrow;

            int dow = (int)DateTime.Today.DayOfWeek;
            DateTime weekStart = DateTime.Today.AddDays(dow == 0 ? -6 : -(dow - 1));
            DateTime weekEnd   = weekStart.AddDays(6);
            return (date.Date >= weekStart && date.Date <= weekEnd)
                   ? date.ToString("dddd")
                   : date.ToString("dd.MM.yyyy dddd");
        }

        private Control BuildGroupHeader(string text, int width, int height)
        {
            var pnl = new Panel
            {
                Width     = width,
                Height    = height,
                BackColor = _listBg,
                Margin    = new Padding(0),
                Padding   = new Padding(0)
            };

            pnl.Controls.Add(new Label
            {
                Text      = text,
                Font      = _fontListHdr,
                ForeColor = Color.FromArgb(40, 60, 100),
                BackColor = Color.Transparent,
                AutoSize  = false,
                Width     = Math.Max(width - 8, 10),
                Height    = _fontListHdr.Height,          // genau Schrifthöhe → darunter exakt HDR_ITEM_GAP
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
                Location  = new Point(4, 0)
            });

            return pnl;
        }

        // ── Termin-Eintrag ────────────────────────────────────────────────

        private TableLayoutPanel BuildAppointmentEntry(ApptInfo appt, int width, int rowH)
        {
            bool  hasLoc   = !string.IsNullOrEmpty(appt.Location);
            bool  hasCat   = !string.IsNullOrEmpty(appt.Categories);
            Color barColor = GetApptBarColor(appt);
            // mit Kategorie: aufgehellte Kategoriefarbe als Zeilen-Hintergrund; ohne: Panel-Hintergrund
            Color rowBg    = hasCat ? Lighten(barColor, 0.80f) : _paneBg;
            var   tbl      = BuildEntryTable(width, rowH, hasLoc ? 2 : 1, rowBg);

            tbl.Controls.Add(new Label
            {
                Text      = appt.AllDayEvent ? "" : appt.Start.ToShortTimeString(),
                Font      = _fontSmall,
                TextAlign = ContentAlignment.MiddleLeft,
                Dock      = DockStyle.Fill,
                AutoEllipsis = false,
                Padding   = new Padding(15, 0, 2, 0),
                Margin    = new Padding(0)
            }, 0, 0);

            var bar = new Panel { BackColor = barColor, Dock = DockStyle.Fill, Margin = new Padding(0) };
            tbl.Controls.Add(bar, 1, 0);
            if (hasLoc) tbl.SetRowSpan(bar, 2);

            tbl.Controls.Add(new Label
            {
                Text      = appt.Subject ?? "",
                Font      = _fontEmoji,
                ForeColor = ContrastText(rowBg),
                TextAlign = ContentAlignment.MiddleLeft,
                Dock      = DockStyle.Fill,
                AutoEllipsis = true,
                Padding   = new Padding(4, 0, 2, 0),
                Margin    = new Padding(0)
            }, 2, 0);

            if (hasLoc)
            {
                // Platzhalter muss die Zelle voll abdecken, sonst scheint rowBg im unteren Strich der Uhrzeit-Spalte durch
                tbl.Controls.Add(new Label { Dock = DockStyle.Fill, Margin = new Padding(0) }, 0, 1);
                tbl.Controls.Add(new Label
                {
                    Text      = appt.Location,
                    Font      = _fontItalic,
                    TextAlign = ContentAlignment.MiddleLeft,
                    Dock      = DockStyle.Fill,
                    AutoEllipsis = true,
                    ForeColor = ContrastTextMuted(rowBg),
                    Padding   = new Padding(4, 0, 2, 0),
                    Margin    = new Padding(0)
                }, 2, 1);
            }

            TintChildren(tbl, rowBg);
            AttachEvents(tbl, appt.Item, BuildApptTooltip(appt));
            return tbl;
        }

        private TableLayoutPanel BuildEntryTable(int width, int rowH, int rows, Color bg)
        {
            var tbl = new TableLayoutPanel
            {
                ColumnCount     = 3,
                RowCount        = rows,
                Width           = width,
                Height          = rows * rowH,
                Padding         = new Padding(0),
                Margin          = new Padding(0),
                CellBorderStyle = TableLayoutPanelCellBorderStyle.None,
                BackColor       = bg
            };
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, COL_TIME));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, COL_BAR));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,  100));
            for (int r = 0; r < rows; r++)
                tbl.RowStyles.Add(new RowStyle(SizeType.Absolute, rowH));
            return tbl;
        }

        private static void TintChildren(TableLayoutPanel tbl, Color bg)
        {
            tbl.BackColor = bg;
            foreach (Control c in tbl.Controls)
            {
                if (c is Panel) continue;                               // Farbbalken — nicht anfassen
                // Spalte 0 (Uhrzeit) Panel-Hintergrund, restliche Zellen transparent (Tabellen-bg)
                c.BackColor = tbl.GetColumn(c) == 0 ? _paneBg : Color.Transparent;
            }
        }

        // ── Events + Tooltip ─────────────────────────────────────────────

        private void AttachEvents(Control ctrl, Outlook.AppointmentItem appt, string tooltip)
        {
            _listToolTip.SetToolTip(ctrl, tooltip);
            ctrl.DoubleClick += (s, e) => OpenAppt(appt);
            ctrl.MouseUp     += (s, e) =>
            {
                if (((MouseEventArgs)e).Button == MouseButtons.Right)
                    { _contextMenuAppt = appt; ctxMenuAppointments.Show(ctrl, ((MouseEventArgs)e).Location); }
            };
            foreach (Control child in ctrl.Controls)
                AttachEvents(child, appt, tooltip);
        }

        private string BuildApptTooltip(ApptInfo appt)
        {
            string s = $"{appt.Start.ToShortTimeString()} – {appt.End.ToShortTimeString()}  {appt.Subject}";
            if (!string.IsNullOrEmpty(appt.Location)) s += "\nOrt: " + appt.Location;
            foreach (string cat in SplitCategories(appt.Categories))
            {
                var c = FindCategory(cat);
                if (c != null) s += "\n – " + c.Name;
            }
            return s;
        }

        // Outlook trennt mehrere Kategorien mit dem Windows-Listentrennzeichen (sList):
        // je nach Regionaleinstellung ',' oder ';' — beide berücksichtigen.
        private static string[] SplitCategories(string categories)
        {
            if (string.IsNullOrEmpty(categories)) return new string[0];
            return categories.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                             .Select(c => c.Trim())
                             .Where(c => c.Length > 0)
                             .ToArray();
        }

        // Kategorie aus der Hauptkategorienliste; null wenn nicht vorhanden. Pro Ladevorgang ein COM-Zugriff je Name.
        private CategoryInfo FindCategory(string name)
        {
            CategoryInfo info;
            if (_categoryCache.TryGetValue(name, out info)) return info;
            Outlook.Category c = null;
            try
            {
                c = Globals.ThisAddIn.Application.Session.Categories[name] as Outlook.Category;
                if (c != null) info = new CategoryInfo(c.Name, c.Color);
            }
            catch { info = null; }
            finally { ComUtil.Release(c); }
            _categoryCache[name] = info;
            return info;
        }

        // Name und Farbe einer Hauptkategorie (ohne COM-Verweis)
        private sealed class CategoryInfo
        {
            internal readonly string Name;
            internal readonly Outlook.OlCategoryColor Color;

            internal CategoryInfo(string name, Outlook.OlCategoryColor color) { Name = name; Color = color; }
        }

        // Termin mit zwischengespeicherten Werten. Start/End werden sofort gelesen, die Anzeigefelder erst beim
        // ersten Zugriff: andere Eigenschaften für alle Termine zu lesen kann Outlook lange blockieren
        // (Messung 30.11.2026). Item bleibt für Öffnen, Löschen und Antworten erhalten.
        private sealed class ApptInfo
        {
            internal readonly Outlook.AppointmentItem Item;
            internal readonly DateTime Start;
            internal readonly DateTime End;
            private string _subject, _location, _categories;
            private bool?  _allDay;

            internal ApptInfo(Outlook.AppointmentItem item)
            {
                Item  = item;
                Start = item.Start;
                End   = item.End;
            }

            internal string Subject     => _subject    ?? (_subject    = Item.Subject    ?? "");
            internal string Location    => _location   ?? (_location   = Item.Location   ?? "");
            internal string Categories  => _categories ?? (_categories = Item.Categories ?? "");
            internal bool   AllDayEvent => (_allDay ?? (_allDay = Item.AllDayEvent)).Value;
        }

        // ── Termin öffnen ─────────────────────────────────────────────────

        private Color GetApptBarColor(ApptInfo appt)
        {
            var cats = SplitCategories(appt.Categories);
            if (cats.Length > 0)
            {
                var c = FindCategory(cats[0]);
                if (c != null) return TranslateCategoryColor(c.Color);
            }
            // ohne (bekannte) Kategorie: einheitlicher Balken
            return _barDefault;
        }

        // ══════════════════════════════════════════════════════════════════
        // Context-Menu Termine
        // ══════════════════════════════════════════════════════════════════

        private void OpenAppt(Outlook.AppointmentItem appt)
        {
            if (appt == null) return;
            var prevOpen = _openAppt;   // Dialog ist modal, ein Refresh darf diesen Termin währenddessen nicht freigeben
            _openAppt = appt;
            try
            {
                if (appt.IsRecurring)
                {
                    using (var f = new FormRecurringOpen
                    {
                        Title   = "Open Recurring Item",
                        Message = "This is one appointment in a series. What do you want to open?"
                    })
                    {
                        if (f.ShowDialog() == DialogResult.OK)
                        {
                            if (f.OpenRecurring) ((Outlook.AppointmentItem)appt.Parent).Display(true);
                            else                 appt.Display(true);
                        }
                    }
                }
                else appt.Display(true);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Termin öffnen: " + ex.Message, "AddIn-Fehler");
            }
            finally { _openAppt = prevOpen; }
            SafeInvalidateAndRefresh("nach Dialog");
        }

        private bool IsInUse(Outlook.AppointmentItem a)
            => ReferenceEquals(a, _contextMenuAppt) || ReferenceEquals(a, _openAppt);

        // Abgelösten Cache freigeben; Termine in Gebrauch (Kontextmenü, Öffnen/Löschen-Dialog) zurückstellen.
        private void ReleaseReplaced(List<ApptInfo> old)
        {
            foreach (var info in old)
            {
                if (IsInUse(info.Item)) _deferredRelease.Add(info.Item);
                else ComUtil.Release(info.Item);
            }
            // früher zurückgestellte Termine, die inzwischen frei sind
            for (int n = _deferredRelease.Count - 1; n >= 0; n--)
            {
                if (IsInUse(_deferredRelease[n])) continue;
                var a = _deferredRelease[n];
                _deferredRelease.RemoveAt(n);
                ComUtil.Release(a);
            }
        }

        private void SafeInvalidateAndRefresh(string trigger)
        {
            try { InvalidateAndRefresh(trigger); }
            catch (Exception ex) { Log("SafeInvalidateAndRefresh", ex); }
        }

        private void mnuItemReplyAllEmail_Click(object sender, EventArgs e)
        {
            if (_contextMenuAppt == null) return;
            try
            {
                var mail = Globals.ThisAddIn.Application.CreateItem(Outlook.OlItemType.olMailItem) as Outlook.MailItem;
                string cur = OutlookHelper.GetEmailAddress(Globals.ThisAddIn.Application.Session.CurrentUser);
                foreach (Outlook.Recipient r in _contextMenuAppt.Recipients)
                {
                    string a = OutlookHelper.GetEmailAddress(r);
                    if (string.IsNullOrEmpty(a)) continue;
                    if (!string.Equals(cur, a, StringComparison.OrdinalIgnoreCase)) mail.Recipients.Add(a);
                }
                mail.Body    = "\n\n" + _contextMenuAppt.Body;
                mail.Subject = Constants.SubjectRE + ": " + _contextMenuAppt.Subject;
                mail.Display();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Reply All: " + ex.Message, "AddIn-Fehler");
            }
            finally { _contextMenuAppt = null; }   // Termin nicht länger festhalten (Freigabe beim nächsten Refresh)
        }

        private void mnuItemDeleteAppointment_Click(object sender, EventArgs e)
        {
            if (_contextMenuAppt == null) return;
            try
            {
                if (_contextMenuAppt.IsRecurring)
                {
                    using (var f = new FormRecurringOpen
                    {
                        Title   = "Warning: Delete Recurring Item",
                        Message = "This is one appointment in a series. What do you want to delete?"
                    })
                    {
                        if (f.ShowDialog() == DialogResult.OK)
                        {
                            if (f.OpenRecurring) ((Outlook.AppointmentItem)_contextMenuAppt.Parent).Delete();
                            else                 _contextMenuAppt.Delete();
                        }
                    }
                }
                else if (MessageBox.Show("Termin wirklich löschen?",
                             "Termin löschen", MessageBoxButtons.YesNo) == DialogResult.Yes)
                    _contextMenuAppt.Delete();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Termin löschen: " + ex.Message, "AddIn-Fehler");
            }
            _contextMenuAppt = null;
            SafeInvalidateAndRefresh("nach Dialog");
        }

        // ══════════════════════════════════════════════════════════════════
        // Kategorie-Farben
        // ══════════════════════════════════════════════════════════════════

        // Kategoriefarbe abdunkeln (factor < 1 = dunkler)
        private static Color Darken(Color c, float factor)
        {
            return Color.FromArgb(
                c.A,
                (int)(c.R * factor),
                (int)(c.G * factor),
                (int)(c.B * factor));
        }

        // sRGB-Kanal (0..1) in lineares Licht (WCAG 2.x)
        private static double SrgbToLinear(double c)
            => c <= 0.03928 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);

        // Relative Luminanz nach WCAG 2.x
        private static double RelLuminance(Color c)
            => 0.2126 * SrgbToLinear(c.R / 255.0)
             + 0.7152 * SrgbToLinear(c.G / 255.0)
             + 0.0722 * SrgbToLinear(c.B / 255.0);

        // WCAG-Kontrastverhältnis gegen Weiß vs. Schwarz vergleichen — Weiß nur wenn es
        // den höheren Kontrast liefert (Crossover bei L ≈ 0.179).
        private static bool PreferWhiteText(Color bg)
        {
            double l = RelLuminance(bg);
            double contrastWhite = (1.0 + 0.05) / (l + 0.05);   // Weiß  über bg
            double contrastBlack = (l + 0.05) / (0.0 + 0.05);   // Schwarz über bg
            return contrastWhite >= contrastBlack;
        }

        // Schriftfarbe mit dem höheren WCAG-Kontrast zum Hintergrund.
        private static Color ContrastText(Color bg)
            => PreferWhiteText(bg) ? Color.White : Color.Black;

        // Gedämpfte Variante (Ort): auf weißem Text hellgrau, auf schwarzem Text Systemgrau.
        private static Color ContrastTextMuted(Color bg)
            => PreferWhiteText(bg) ? Color.FromArgb(235, 235, 235) : SystemColors.GrayText;

        // Kategoriefarbe aufhellen — Richtung Weiß mischen (amount 0 = Original, 1 = weiß)
        private static Color Lighten(Color c, float amount)
        {
            return Color.FromArgb(
                c.A,
                (int)(c.R + (255 - c.R) * amount),
                (int)(c.G + (255 - c.G) * amount),
                (int)(c.B + (255 - c.B) * amount));
        }

        private Color TranslateCategoryColor(Outlook.OlCategoryColor col)
        {
            switch (col)
            {
                case Outlook.OlCategoryColor.olCategoryColorRed:        return Color.Red;
                case Outlook.OlCategoryColor.olCategoryColorOrange:     return Color.FromArgb(0xF5, 0xA0, 0x30);
                case Outlook.OlCategoryColor.olCategoryColorPeach:      return Color.FromArgb(0xF5, 0xA0, 0x30);
                case Outlook.OlCategoryColor.olCategoryColorYellow:     return Color.Gold;
                case Outlook.OlCategoryColor.olCategoryColorGreen:      return Color.Green;
                case Outlook.OlCategoryColor.olCategoryColorTeal:       return Color.Teal;
                case Outlook.OlCategoryColor.olCategoryColorOlive:      return Color.Olive;
                case Outlook.OlCategoryColor.olCategoryColorBlue:       return Color.FromArgb(0x20, 0x60, 0xC0);
                case Outlook.OlCategoryColor.olCategoryColorPurple:     return Color.Purple;
                case Outlook.OlCategoryColor.olCategoryColorMaroon:     return Color.FromArgb(0x8B, 0x30, 0x50);
                case Outlook.OlCategoryColor.olCategoryColorSteel:      return Color.LightSteelBlue;
                case Outlook.OlCategoryColor.olCategoryColorDarkSteel:  return Color.SteelBlue;
                case Outlook.OlCategoryColor.olCategoryColorGray:       return Color.Gray;
                case Outlook.OlCategoryColor.olCategoryColorDarkGray:   return Color.DarkGray;
                case Outlook.OlCategoryColor.olCategoryColorBlack:      return Color.Black;
                case Outlook.OlCategoryColor.olCategoryColorDarkRed:    return Color.DarkRed;
                case Outlook.OlCategoryColor.olCategoryColorDarkOrange: return Color.DarkOrange;
                case Outlook.OlCategoryColor.olCategoryColorDarkPeach:  return Color.DarkSalmon;
                case Outlook.OlCategoryColor.olCategoryColorDarkYellow: return Color.DarkGoldenrod;
                case Outlook.OlCategoryColor.olCategoryColorDarkGreen:  return Color.DarkGreen;
                case Outlook.OlCategoryColor.olCategoryColorDarkTeal:   return Color.DarkCyan;
                case Outlook.OlCategoryColor.olCategoryColorDarkOlive:  return Color.DarkOliveGreen;
                case Outlook.OlCategoryColor.olCategoryColorDarkBlue:   return Color.DarkBlue;
                case Outlook.OlCategoryColor.olCategoryColorDarkPurple: return Color.DarkViolet;
                case Outlook.OlCategoryColor.olCategoryColorDarkMaroon: return Darken(Color.FromArgb(0x8B, 0x30, 0x50), 0.70f);
                default:                                                 return Color.SteelBlue;
            }
        }
    }
}
