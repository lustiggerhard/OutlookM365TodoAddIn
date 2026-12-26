/**
 * @file    ThisAddIn.cs
 * @brief   VSTO Add-In Einstiegspunkt.
 * @author  Gerhard Lustig <gerhard@lustig.at>
 * @version 1.14.0
 * @date    2026-12-26
 * @history
 *   1.14.0 2026-12-26  Start ohne Outlook-Fenster (z. B. per COM-Skript gestartet):
 *                      - CreateTaskPane gibt bei fehlendem ActiveExplorer nicht mehr mit MessageBox auf,
 *                        sondern wartet auf Application.Explorers.NewExplorer und legt das Pane an,
 *                        sobald das erste Fenster erscheint (WaitForExplorer/Explorers_NewExplorer).
 *                      - Guard gegen doppeltes Anlegen des Panes (mehrere NewExplorer-Events/Retry-Ketten).
 *                      - Shutdown hängt NewExplorer ab und gibt Explorers frei.
 *   1.13.0 2026-12-22  Pane fehlte nach dem Start / Startverzögerung:
 *                      - Settings.Visible wird nur noch in ToDoTaskPane_VisibleChanged geändert. Ausblenden
 *                        gilt erst als Benutzeraktion, wenn das Explorer-Fenster HIDE_CONFIRM_MS später noch
 *                        offen ist (_hideTimer, Explorer_Close). Quit und Deactivate lesen den Live-Wert
 *                        nicht mehr: ein von Outlook ausgeblendetes Pane wurde sonst als "aus" gespeichert.
 *                      - Kalender-Events werden erst nach dem ersten Zeichnen des Panes angehängt.
 *                      - Ausgeblendetes Pane: Kalenderänderungen/30-min-Timer laden erst beim Einblenden.
 *                      - Reloads durch Kalenderänderungen frühestens alle ITEM_REFRESH_MIN_MS.
 *                      - Log: Startphasen, Retries, Fehler beim Anlegen, Sichtbarkeitswechsel.
 *   1.12.0 2026-12-03  Best-Practice-Review (COM-Events/Shutdown):
 *                      - Alle von Outlook aufgerufenen Event-Handler (Deactivate, VisibleChanged, Quit,
 *                        Activate, ItemAdd/Change/Remove, SizeChanged) fangen Exceptions ab und loggen sie.
 *                      - Shutdown hängt alle Handler ab (Items, Explorer, Quit, VisibleChanged, SizeChanged),
 *                        entsorgt die Timer und gibt Items/Folder/Explorer per ComUtil frei.
 *   1.11.0 2026-12-03  Fehlerbereinigung nach Code-Review:
 *                      - Kalender-Events (ItemAdd/Change/Remove) für alle Stores, die auch die Terminliste
 *                        liest (Einstellung Accounts), nicht nur für den Default-Store.
 *                      - CreateTaskPane: Retry bei E_FAIL nur noch für das Anlegen von Control + Task Pane;
 *                        das Verdrahten (Events, Timer) läuft genau einmal. Ein bei fehlgeschlagenem
 *                        CustomTaskPanes.Add angelegtes Control wird entsorgt (keine doppelten Panes/Handler).
 *   1.10.0 2026-12-01  Doppelte Accounts-Zuweisung entfernt (setzt der Konstruktor von
 *                      AppointmentsControl). Laufzeitmessung Startup/CreateTaskPane (PERF_TRACE).
 *   1.9.3  2026-11-30  Diagnose-Trace (Startup/CreateTaskPane) wieder entfernt; Fehler-Log bleibt.
 *   1.9.2  2026-11-30  Diagnose: Startup- und CreateTaskPane-Schritte ins Log.
 *   1.9.1  2026-11-30  Diagnose: verschluckte Exceptions in RefreshAppControl ins Log
 *                      (AppointmentsControl.Log → %TEMP%\OutlookM365TodoAddIn.log).
 *   1.9.0  2026-11-30  Fehlerbereinigung nach Code-Review:
 *                      - Items (Kalender) und Explorer in Klassenfeldern gehalten — an lokalen/
 *                        temporären COM-Objekten gehen die Event-Handler nach einem GC-Lauf verloren.
 *                      - ItemAdd/Change/Remove entprellt (_itemEventTimer, 750 ms) statt Voll-Reload
 *                        pro Event (Sync mit vielen Items).
 *                      - VisibleChanged vor dem Setzen von Visible angehängt + Ribbon-Toggle nach
 *                        dem Erstellen synchronisiert (Button war beim Start unchecked).
 *                      - PowerModeChanged auf den UI-Thread marshallen (BeginInvoke).
 *                      - Timer-Callbacks mit try/catch; RegistryKey per using geschlossen.
 *   1.8.0  2026-09-25  CreateTaskPane: Retry-Logik (max. 5x, 1s/2s/3s/4s/5s) bei
 *                      COMException E_FAIL statt fixem 1000ms-Startup-Delay.
 *                      ActiveExplorer()-Null-Check vor Event-Hookup.
 *   1.7.0  2026-05-19  ItemAdd/Change/Remove + TryResumeRefresh rufen jetzt
 *                      InvalidateAndRefresh() statt RetrieveData() — Cache wird
 *                      bei externen Datenänderungen korrekt geleert.
 *   1.6.0  2026-05-19  Task-Panel entfernt (ShowTasks weg); appControl_SizeChanged
 *                      debounced via _widthTimer (500 ms) statt direktem Save pro Pixel.
 *   1.5.0  2026-05-03  _isShuttingDown: verhindert dass VSTO-Cleanup den Visible-State
 *                      nach Application_Quit überschreibt.
 *   1.4.0  2026-05-03  OnPowerModeChanged: Retry-Logik nach Resume (max. 3 Versuche,
 *                      erster Versuch nach 5s, Folge-Versuche nach je 10s).
 *   1.3.0  2026-04-24  PowerModeChanged: bei Resume nach Sleep/Hibernate neu aufbauen.
 *   1.2.0  2026-04-23  Explorer_Activate: Visible-State wiederherstellen.
 *   1.1.0  2026-04-20  Initiale Version mit Refresh-Timer und Kalender-Events.
 */

using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookM365TodoAddIn
{
    public partial class ThisAddIn
    {
        public AppointmentsControl AppControl { get; set; }
        public Microsoft.Office.Tools.CustomTaskPane ToDoTaskPane { get; set; }
        private bool _taskPaneCreated = false;
        private bool _isShuttingDown = false;
        private System.Windows.Forms.Timer _refreshTimer;
        private System.Windows.Forms.Timer _widthTimer;
        private System.Windows.Forms.Timer _itemEventTimer;
        private System.Windows.Forms.Timer _hideTimer;      // bestätigt ein Ausblenden als Benutzeraktion
        private System.Windows.Forms.Timer _hookTimer;      // hängt die Kalender-Events nach dem ersten Zeichnen an
        private bool _explorerClosed = false;               // Fenster mit dem Task Pane wurde geschlossen
        private bool _refreshPending = false;               // Änderung bei ausgeblendetem Pane, beim Einblenden laden
        private DateTime _lastRefreshUtc = DateTime.MinValue;

        // So lange muss das Pane bei offenem Fenster ausgeblendet bleiben, bis "aus" gespeichert wird (ms)
        private const int HIDE_CONFIRM_MS = 1000;
        // Verzögerung bis zum Anhängen der Kalender-Events (ms); kürzer als der 300-ms-Timer der Erstladung
        private const int HOOK_DELAY_MS = 50;
        // Entprellung der Kalender-Events (ms)
        private const int ITEM_DEBOUNCE_MS = 750;
        // Mindestabstand zwischen zwei Reloads durch Kalender-Events (ms)
        private const int ITEM_REFRESH_MIN_MS = 10000;

        // COM-Objekte, an denen Events hängen: müssen in Klassenfeldern leben,
        // sonst sammelt der GC den RCW ein und die Events feuern nicht mehr.
        private readonly List<Outlook.Folder> _calFolders   = new List<Outlook.Folder>();
        private readonly List<Outlook.Items>  _calItemsList = new List<Outlook.Items>();
        private Outlook.Explorer _explorer;

        // Explorers-Auflistung für den NewExplorer-Event (nur solange noch kein Fenster da war).
        private Outlook.Explorers _explorers;
        // true, solange ein per NewExplorer ausgelöster Anlegeversuch auf seinen Timer wartet.
        private bool _newExplorerPending = false;

        // E_FAIL HRESULT als signed int (0x80004005)
        private const int HRESULT_E_FAIL = unchecked((int)0x80004005);

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            try
            {
                AppointmentsControl.Log("Startup: Settings.Visible=" + Properties.Settings.Default.Visible);
                this.AddRegistryNotification();
                SystemEvents.PowerModeChanged += OnPowerModeChanged;

                var startupTimer = new System.Windows.Forms.Timer { Interval = 1000 };
                startupTimer.Tick += (s, ev) =>
                {
                    startupTimer.Stop();
                    startupTimer.Dispose();
                    CreateTaskPane(5, 1000);
                };
                startupTimer.Start();
            }
            catch (Exception exc)
            {
                MessageBox.Show(string.Format("Error starting Calendar AddIn: {0}", exc.ToString()));
            }
        }

        private void OnPowerModeChanged(object sender, PowerModeChangedEventArgs e)
        {
            if (e.Mode != PowerModes.Resume) return;
            // SystemEvents kann auf einem eigenen Thread feuern — auf den UI-Thread wechseln,
            // bevor ein WinForms-Timer erstellt bzw. auf Outlook zugegriffen wird.
            try
            {
                var ctl = AppControl;
                if (ctl == null || !ctl.IsHandleCreated) return;
                ctl.BeginInvoke((Action)(() => TryResumeRefresh(5000, 3)));
            }
            catch { /* Control bereits entsorgt (Shutdown) */ }
        }

        // Nach Resume: erst nach 5s versuchen (MAPI/Exchange braucht Zeit).
        // Bei Fehler bis zu retriesLeft-mal nach 10s wiederholen.
        private void TryResumeRefresh(int delayMs, int retriesLeft)
        {
            var t = new System.Windows.Forms.Timer { Interval = delayMs };
            t.Tick += (s, ev) =>
            {
                t.Stop();
                t.Dispose();
                try
                {
                    if (AppControl == null || !AppControl.IsHandleCreated) return;
                    AppControl.Invalidate(true);
                    AppControl.Refresh();
                    AppControl.InvalidateAndRefresh("Resume");
                }
                catch
                {
                    if (retriesLeft > 0)
                        TryResumeRefresh(10000, retriesLeft - 1);
                }
            };
            t.Start();
        }

        // Retry-Wrapper: ActiveExplorer() ist beim Startup manchmal noch nicht bereit
        // (Window-Handle noch nicht valide) -> CustomTaskPanes.Add wirft dann E_FAIL.
        // Statt fixem Delay: bei E_FAIL erneut versuchen, Delay steigt pro Versuch um 1s.
        // Nur Phase 1 (Control + Task Pane anlegen) wird wiederholt; Phase 2 (WireTaskPane) läuft
        // genau einmal, sonst entstünden bei einem späteren E_FAIL doppelte Panes und Event-Handler.
        private void CreateTaskPane(int retriesLeft, int nextDelayMs)
        {
            // Pane existiert bereits (zweiter NewExplorer-Event, parallele Retry-Kette) oder Outlook fährt herunter
            if (_isShuttingDown || ToDoTaskPane != null) return;

            var swPane = System.Diagnostics.Stopwatch.StartNew();
            Outlook.Explorer explorer;

            // Phase 1: Control + Task Pane anlegen (mit Retry)
            try
            {
                explorer = this.Application.ActiveExplorer();
                if (explorer == null)
                {
                    if (retriesLeft > 0)
                    {
                        ScheduleTaskPaneRetry(retriesLeft, nextDelayMs);
                        return;
                    }
                    // Kein Fenster (Outlook z. B. per COM-Skript ohne UI gestartet): auf das erste Fenster warten
                    AppointmentsControl.Log("ThisAddIn.CreateTaskPane: kein ActiveExplorer nach allen Versuchen — warte auf NewExplorer");
                    WaitForExplorer();
                    return;
                }

                var ctl = new AppointmentsControl();
                try
                {
                    ToDoTaskPane = this.CustomTaskPanes.Add(ctl, " ");
                }
                catch
                {
                    ctl.Dispose();   // Control wird beim Retry neu angelegt — das alte nicht liegen lassen
                    throw;
                }
                this.AppControl = ctl;
            }
            catch (COMException comExc) when (comExc.HResult == HRESULT_E_FAIL)
            {
                if (retriesLeft > 0)
                    ScheduleTaskPaneRetry(retriesLeft, nextDelayMs);
                else
                {
                    AppointmentsControl.Log("ThisAddIn.CreateTaskPane: E_FAIL nach allen Versuchen", comExc);
                    MessageBox.Show(string.Format("Error creating TaskPane (nach allen Retries): {0}", comExc.ToString()));
                }
                return;
            }
            catch (Exception exc)
            {
                AppointmentsControl.Log("ThisAddIn.CreateTaskPane", exc);
                MessageBox.Show(string.Format("Error creating TaskPane: {0}", exc.ToString()));
                return;
            }

            // Pane ist angelegt: auf weitere Fenster muss nicht mehr gewartet werden
            UnhookNewExplorer();

            // Phase 2: Events, Timer und Einstellungen verdrahten (ohne Retry)
            try
            {
                WireTaskPane(explorer);
                AppointmentsControl.Log("CreateTaskPane: " + swPane.ElapsedMilliseconds + " ms, Visible=" + ToDoTaskPane.Visible
                    + ", Versuche übrig: " + retriesLeft);
            }
            catch (Exception exc)
            {
                AppointmentsControl.Log("ThisAddIn.WireTaskPane", exc);
                MessageBox.Show(string.Format("Error creating TaskPane: {0}", exc.ToString()));
            }
        }

        // Wartet auf das erste Outlook-Fenster. Explorers muss in einem Klassenfeld leben,
        // sonst sammelt der GC den RCW ein und NewExplorer feuert nicht mehr.
        private void WaitForExplorer()
        {
            if (_explorers != null) return;
            try
            {
                _explorers = this.Application.Explorers;
                ((Outlook.ExplorersEvents_Event)_explorers).NewExplorer += Explorers_NewExplorer;
            }
            catch (Exception ex)
            {
                AppointmentsControl.Log("ThisAddIn.WaitForExplorer", ex);
                ComUtil.Release(_explorers);
                _explorers = null;
            }
        }

        // Erstes Fenster ist da: Pane nach kurzer Verzögerung anlegen (Fenster ist im Event noch nicht fertig).
        private void Explorers_NewExplorer(Outlook.Explorer explorer)
        {
            try
            {
                if (_isShuttingDown || ToDoTaskPane != null || _newExplorerPending) return;
                _newExplorerPending = true;
                AppointmentsControl.Log("Explorers_NewExplorer: Fenster erschienen — lege Task Pane an");
                var t = new System.Windows.Forms.Timer { Interval = 1000 };
                t.Tick += (s, ev) =>
                {
                    t.Stop();
                    t.Dispose();
                    _newExplorerPending = false;
                    try { CreateTaskPane(5, 1000); }
                    catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.Explorers_NewExplorer: CreateTaskPane", ex); }
                };
                t.Start();
            }
            catch (Exception ex)
            {
                _newExplorerPending = false;
                AppointmentsControl.Log("ThisAddIn.Explorers_NewExplorer", ex);
            }
        }

        private void UnhookNewExplorer()
        {
            if (_explorers == null) return;
            try { ((Outlook.ExplorersEvents_Event)_explorers).NewExplorer -= Explorers_NewExplorer; }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.UnhookNewExplorer", ex); }
            ComUtil.Release(_explorers);
            _explorers = null;
        }

        private void WireTaskPane(Outlook.Explorer explorer)
        {
            // Handler vor dem Setzen von Visible anhängen, damit der Ribbon-Toggle mitzieht
            // (_taskPaneCreated ist hier noch false → Settings werden dabei nicht überschrieben).
            ToDoTaskPane.VisibleChanged += ToDoTaskPane_VisibleChanged;
            ToDoTaskPane.Visible = Properties.Settings.Default.Visible;
            ToDoTaskPane.Width = Properties.Settings.Default.Width;
            ToDoTaskPane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
            ToDoTaskPane.DockPositionRestrict = Office.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoHorizontal;
            SyncRibbonToggle();

            // Breite nur alle 500 ms speichern (nicht auf jeden Resize-Pixel)
            _widthTimer = new System.Windows.Forms.Timer { Interval = 500 };
            _widthTimer.Tick += (s, e) =>
            {
                _widthTimer.Stop();
                try { Properties.Settings.Default.Width = ToDoTaskPane.Width; }
                catch { /* TaskPane nicht (mehr) verfügbar */ }
            };
            this.AppControl.SizeChanged += appControl_SizeChanged;

            // Ausblenden erst speichern, wenn das Fenster danach noch offen ist (sonst war es Outlook beim Schließen)
            _hideTimer = new System.Windows.Forms.Timer { Interval = HIDE_CONFIRM_MS };
            _hideTimer.Tick += (s, e) => ConfirmHide();

            _taskPaneCreated = true;

            // Kalender-Änderungen überwachen.
            // Entprellt: ein Sync löst viele ItemChange-Events aus — erst 750 ms nach dem
            // letzten Event einmal neu laden, frühestens ITEM_REFRESH_MIN_MS nach dem vorigen Reload.
            _itemEventTimer = new System.Windows.Forms.Timer { Interval = ITEM_DEBOUNCE_MS };
            _itemEventTimer.Tick += (s, e) =>
            {
                _itemEventTimer.Stop();
                RefreshAppControl();
            };
            _lastRefreshUtc = DateTime.UtcNow;   // die Erstladung folgt gleich

            this.AppControl.SelectedDate = DateTime.Today;

            // Der Durchlauf über alle Stores blockiert den UI-Thread: erst das Pane zeichnen lassen.
            // Läuft vor der Erstladung (300 ms), damit dazwischen keine Kalenderänderung verloren geht.
            _hookTimer = new System.Windows.Forms.Timer { Interval = HOOK_DELAY_MS };
            _hookTimer.Tick += (s, e) =>
            {
                _hookTimer.Stop();
                if (_isShuttingDown) return;
                try
                {
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    HookCalendarItems();
                    AppointmentsControl.Log("HookCalendarItems: " + sw.ElapsedMilliseconds + " ms, " + _calItemsList.Count + " Kalender");
                }
                catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.HookCalendarItems", ex); }
            };
            _hookTimer.Start();

            ((Microsoft.Office.Interop.Outlook.ApplicationEvents_11_Event)this.Application).Quit
                += Application_Quit;

            _explorer = explorer;
            ((Outlook.ExplorerEvents_10_Event)_explorer).Deactivate += ThisAddIn_Deactivate;
            ((Outlook.ExplorerEvents_10_Event)_explorer).Activate   += Explorer_Activate;
            ((Outlook.ExplorerEvents_10_Event)_explorer).Close      += Explorer_Close;

            // Auto-Refresh alle 30 Minuten
            _refreshTimer = new System.Windows.Forms.Timer { Interval = 30 * 60 * 1000 };
            _refreshTimer.Tick += (s, e) => RefreshAppControl();
            _refreshTimer.Start();
        }

        // Kalender-Events für dieselben Stores, die AppointmentsControl liest (Accounts; leer = alle).
        // Folder und Items in Klassenfeldern halten, sonst gehen die Events nach einem GC-Lauf verloren.
        private void HookCalendarItems()
        {
            StringCollection acc = AppControl != null ? AppControl.Accounts : null;
            foreach (Outlook.Store store in this.Application.Session.Stores)
            {
                try
                {
                    if (!(acc == null || acc.Count == 0 || acc.Contains(store.DisplayName))) continue;
                    var folder = store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar) as Outlook.Folder;
                    if (folder == null) continue;
                    var items = folder.Items;
                    ((Outlook.ItemsEvents_Event)items).ItemAdd    += CalItems_ItemAddOrChange;
                    ((Outlook.ItemsEvents_Event)items).ItemChange += CalItems_ItemAddOrChange;
                    ((Outlook.ItemsEvents_Event)items).ItemRemove += CalItems_ItemRemove;
                    _calFolders.Add(folder);
                    _calItemsList.Add(items);
                }
                catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.HookCalendarItems: Store übersprungen", ex); }
            }
        }

        private void CalItems_ItemAddOrChange(object item) { ScheduleItemRefresh(); }
        private void CalItems_ItemRemove()                 { ScheduleItemRefresh(); }

        private void ScheduleItemRefresh()
        {
            try
            {
                if (_isShuttingDown || _itemEventTimer == null) return;
                _itemEventTimer.Stop();
                double sinceLast = (DateTime.UtcNow - _lastRefreshUtc).TotalMilliseconds;
                int wait = ITEM_DEBOUNCE_MS;
                // sinceLast < 0: Systemuhr wurde zurückgestellt, dann nur entprellen
                if (sinceLast >= 0 && sinceLast < ITEM_REFRESH_MIN_MS)
                    wait = Math.Max(ITEM_DEBOUNCE_MS, (int)(ITEM_REFRESH_MIN_MS - sinceLast));
                _itemEventTimer.Interval = wait;
                _itemEventTimer.Start();
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.ScheduleItemRefresh", ex); }
        }

        // Terminliste neu laden; COM-Fehler dürfen nicht unbehandelt in die Outlook-Message-Loop.
        private void RefreshAppControl()
        {
            try
            {
                if (_isShuttingDown || _explorerClosed) return;
                if (AppControl == null || !AppControl.IsHandleCreated) return;
                if (ToDoTaskPane != null && !ToDoTaskPane.Visible)
                {
                    _refreshPending = true;   // nicht sichtbar: erst beim Einblenden laden
                    return;
                }
                _refreshPending = false;
                try     { AppControl.InvalidateAndRefresh("Kalenderänderung/30-min-Timer"); }
                finally { _lastRefreshUtc = DateTime.UtcNow; }
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.RefreshAppControl", ex); }
        }

        private void SyncRibbonToggle()
        {
            try
            {
                TodoRibbonAddIn rbn = Globals.Ribbons.TodoRibbonAddIn;
                if (rbn != null)
                    rbn.btnToggleTodo.Checked = ToDoTaskPane != null && ToDoTaskPane.Visible;
            }
            catch { /* Ribbon noch nicht geladen — TodoRibbonAddIn_Load setzt den Status selbst */ }
        }

        private void ScheduleTaskPaneRetry(int retriesLeft, int delayMs)
        {
            AppointmentsControl.Log("CreateTaskPane: nächster Versuch in " + delayMs + " ms, Versuche übrig: " + (retriesLeft - 1));
            var retryTimer = new System.Windows.Forms.Timer { Interval = delayMs };
            retryTimer.Tick += (s, ev) =>
            {
                retryTimer.Stop();
                retryTimer.Dispose();
                CreateTaskPane(retriesLeft - 1, delayMs + 1000);
            };
            retryTimer.Start();
        }

        private void Explorer_Activate()
        {
            try
            {
                if (_isShuttingDown || !_taskPaneCreated || ToDoTaskPane == null) return;
                // Ausblenden wird gerade bestätigt (_hideTimer): nicht sofort wieder einblenden
                if (_hideTimer != null && _hideTimer.Enabled) return;
                bool shouldBeVisible = Properties.Settings.Default.Visible;
                if (ToDoTaskPane.Visible != shouldBeVisible)
                    ToDoTaskPane.Visible = shouldBeVisible;
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.Explorer_Activate", ex); }
        }

        // Das Fenster mit dem Task Pane wird geschlossen: ein Ausblenden ab jetzt kommt von Outlook.
        private void Explorer_Close()
        {
            try
            {
                _explorerClosed = true;
                if (_hideTimer != null) _hideTimer.Stop();
                AppointmentsControl.Log("Explorer_Close: Settings.Visible=" + Properties.Settings.Default.Visible);
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.Explorer_Close", ex); }
        }

        private void Application_Quit()
        {
            // Settings.Visible ist bereits aktuell (ToDoTaskPane_VisibleChanged). Den Live-Wert hier nicht
            // lesen: das Fenster ist schon geschlossen und das Pane kann von Outlook ausgeblendet sein.
            _isShuttingDown = true;
            try
            {
                if (_hideTimer != null) _hideTimer.Stop();
                Properties.Settings.Default.Save();
                AppointmentsControl.Log("Application_Quit: Settings.Visible=" + Properties.Settings.Default.Visible);
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.Application_Quit", ex); }
        }

        private void appControl_SizeChanged(object sender, EventArgs e)
        {
            try
            {
                if (_widthTimer == null) return;
                _widthTimer.Stop();
                _widthTimer.Start();
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.appControl_SizeChanged", ex); }
        }

        // Einzige Stelle, die Settings.Visible ändert: Einblenden sofort, Ausblenden nach Bestätigung.
        private void ToDoTaskPane_VisibleChanged(object sender, EventArgs e)
        {
            try
            {
                if (_isShuttingDown) return;
                if (_taskPaneCreated && ToDoTaskPane != null)
                {
                    bool visible = ToDoTaskPane.Visible;
                    AppointmentsControl.Log("VisibleChanged: Visible=" + visible + (_explorerClosed ? " (Fenster geschlossen)" : ""));
                    if (_explorerClosed) return;
                    _hideTimer.Stop();
                    if (visible)
                    {
                        Properties.Settings.Default.Visible = true;
                        if (_refreshPending) ScheduleItemRefresh();
                    }
                    else _hideTimer.Start();
                }
                SyncRibbonToggle();
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.ToDoTaskPane_VisibleChanged", ex); }
        }

        // Fenster nach HIDE_CONFIRM_MS noch offen und Pane weiterhin ausgeblendet: Benutzer hat es geschlossen.
        private void ConfirmHide()
        {
            try
            {
                _hideTimer.Stop();
                if (_isShuttingDown || _explorerClosed || ToDoTaskPane == null || ToDoTaskPane.Visible) return;
                Properties.Settings.Default.Visible = false;
                Properties.Settings.Default.Save();
                AppointmentsControl.Log("Ausblenden gespeichert: Settings.Visible=False");
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.ConfirmHide", ex); }
        }

        private void ThisAddIn_Deactivate()
        {
            try
            {
                if (_isShuttingDown) return;
                Properties.Settings.Default.Save();
            }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.ThisAddIn_Deactivate", ex); }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            // Erst alle Handler abhängen, damit Outlook beim Herunterfahren nichts mehr zustellt.
            SystemEvents.PowerModeChanged -= OnPowerModeChanged;
            DisposeTimer(ref _refreshTimer);
            DisposeTimer(ref _widthTimer);
            DisposeTimer(ref _itemEventTimer);
            DisposeTimer(ref _hideTimer);
            DisposeTimer(ref _hookTimer);
            UnhookOutlookEvents();
            try { if (ToDoTaskPane != null) ToDoTaskPane.VisibleChanged -= ToDoTaskPane_VisibleChanged; }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn_Shutdown: VisibleChanged", ex); }
            try { if (AppControl != null) AppControl.SizeChanged -= appControl_SizeChanged; }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn_Shutdown: SizeChanged", ex); }

            // Application_Quit hat bereits den korrekten Visible-Wert gespeichert —
            // kein Save() mehr wenn über Quit gefahren, sonst überschreibt VSTO-State den echten Wert.
            if (!_isShuttingDown)
            {
                try { Properties.Settings.Default.Save(); }
                catch (Exception ex) { AppointmentsControl.Log("ThisAddIn_Shutdown: Save", ex); }
            }
        }

        private static void DisposeTimer(ref System.Windows.Forms.Timer timer)
        {
            if (timer == null) return;
            try { timer.Stop(); timer.Dispose(); }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.DisposeTimer", ex); }
            timer = null;
        }

        // Outlook-Events abhängen und die dafür gehaltenen COM-Objekte freigeben.
        private void UnhookOutlookEvents()
        {
            UnhookNewExplorer();

            for (int n = 0; n < _calItemsList.Count; n++)
            {
                try
                {
                    var ev = (Outlook.ItemsEvents_Event)_calItemsList[n];
                    ev.ItemAdd    -= CalItems_ItemAddOrChange;
                    ev.ItemChange -= CalItems_ItemAddOrChange;
                    ev.ItemRemove -= CalItems_ItemRemove;
                }
                catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.UnhookOutlookEvents: Items", ex); }
            }
            ComUtil.ReleaseAll(_calItemsList);
            ComUtil.ReleaseAll(_calFolders);
            _calItemsList.Clear();
            _calFolders.Clear();

            try { ((Outlook.ApplicationEvents_11_Event)this.Application).Quit -= Application_Quit; }
            catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.UnhookOutlookEvents: Quit", ex); }

            if (_explorer != null)
            {
                try
                {
                    var ev = (Outlook.ExplorerEvents_10_Event)_explorer;
                    ev.Deactivate -= ThisAddIn_Deactivate;
                    ev.Activate   -= Explorer_Activate;
                    ev.Close      -= Explorer_Close;
                }
                catch (Exception ex) { AppointmentsControl.Log("ThisAddIn.UnhookOutlookEvents: Explorer", ex); }
                ComUtil.Release(_explorer);
                _explorer = null;
            }
        }

        private void AddRegistryNotification()
        {
            string subKey = @"Software\Microsoft\Office\Outlook\Addins\OutlookM365TodoAddIn";
            using (Microsoft.Win32.RegistryKey rk =
                       Microsoft.Win32.Registry.CurrentUser.OpenSubKey(subKey, true)
                       ?? Microsoft.Win32.Registry.CurrentUser.CreateSubKey(subKey))
            {
                if (rk == null) return;
                if (!(rk.GetValue("RequireShutdownNotification", 0) is int v) || v == 0)
                    rk.SetValue("RequireShutdownNotification", 1, Microsoft.Win32.RegistryValueKind.DWord);
            }
        }

        #region VSTO generated code
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        #endregion
    }
}