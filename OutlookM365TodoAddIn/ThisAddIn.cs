/**
 * @file    ThisAddIn.cs
 * @brief   VSTO Add-In Einstiegspunkt.
 * @author  Gerhard Lustig <gerhard@lustig.at>
 * @version 1.11.0
 * @date    2026-12-03
 * @history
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

        // COM-Objekte, an denen Events hängen: müssen in Klassenfeldern leben,
        // sonst sammelt der GC den RCW ein und die Events feuern nicht mehr.
        private readonly List<Outlook.Folder> _calFolders   = new List<Outlook.Folder>();
        private readonly List<Outlook.Items>  _calItemsList = new List<Outlook.Items>();
        private Outlook.Explorer _explorer;

        // E_FAIL HRESULT als signed int (0x80004005)
        private const int HRESULT_E_FAIL = unchecked((int)0x80004005);

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            try
            {
                AppointmentsControl.Perf("Startup");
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
                    MessageBox.Show("Error creating TaskPane: kein ActiveExplorer nach mehreren Versuchen.");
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
                    MessageBox.Show(string.Format("Error creating TaskPane (nach allen Retries): {0}", comExc.ToString()));
                return;
            }
            catch (Exception exc)
            {
                MessageBox.Show(string.Format("Error creating TaskPane: {0}", exc.ToString()));
                return;
            }

            // Phase 2: Events, Timer und Einstellungen verdrahten (ohne Retry)
            try
            {
                WireTaskPane(explorer);
                AppointmentsControl.Perf("CreateTaskPane: " + swPane.ElapsedMilliseconds + " ms (Versuche übrig: " + retriesLeft + ")");
            }
            catch (Exception exc)
            {
                AppointmentsControl.Log("ThisAddIn.WireTaskPane", exc);
                MessageBox.Show(string.Format("Error creating TaskPane: {0}", exc.ToString()));
            }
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

            _taskPaneCreated = true;

            // Kalender-Änderungen überwachen.
            // Entprellt: ein Sync löst viele ItemChange-Events aus — erst 750 ms nach dem
            // letzten Event einmal neu laden.
            _itemEventTimer = new System.Windows.Forms.Timer { Interval = 750 };
            _itemEventTimer.Tick += (s, e) =>
            {
                _itemEventTimer.Stop();
                RefreshAppControl();
            };

            this.AppControl.SelectedDate = DateTime.Today;
            HookCalendarItems();

            ((Microsoft.Office.Interop.Outlook.ApplicationEvents_11_Event)this.Application).Quit
                += Application_Quit;

            _explorer = explorer;
            ((Outlook.ExplorerEvents_10_Event)_explorer).Deactivate += ThisAddIn_Deactivate;
            ((Outlook.ExplorerEvents_10_Event)_explorer).Activate   += Explorer_Activate;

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
            if (_isShuttingDown || _itemEventTimer == null) return;
            _itemEventTimer.Stop();
            _itemEventTimer.Start();
        }

        // Terminliste neu laden; COM-Fehler dürfen nicht unbehandelt in die Outlook-Message-Loop.
        private void RefreshAppControl()
        {
            try
            {
                if (AppControl != null && AppControl.IsHandleCreated) AppControl.InvalidateAndRefresh("Kalenderänderung/30-min-Timer");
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
                if (!_taskPaneCreated || ToDoTaskPane == null) return;
                bool shouldBeVisible = Properties.Settings.Default.Visible;
                if (ToDoTaskPane.Visible != shouldBeVisible)
                    ToDoTaskPane.Visible = shouldBeVisible;
            }
            catch { }
        }

        private void Application_Quit()
        {
            // Visible-State einfrieren — VSTO-Cleanup löst danach VisibleChanged aus,
            // das darf den gespeicherten Wert nicht überschreiben.
            _isShuttingDown = true;
            if (_taskPaneCreated && ToDoTaskPane != null)
                Properties.Settings.Default.Visible = ToDoTaskPane.Visible;
            Properties.Settings.Default.Save();
        }

        private void appControl_SizeChanged(object sender, EventArgs e)
        {
            _widthTimer.Stop();
            _widthTimer.Start();
        }

        private void ToDoTaskPane_VisibleChanged(object sender, EventArgs e)
        {
            if (_isShuttingDown) return;
            if (_taskPaneCreated && ToDoTaskPane != null)
                Properties.Settings.Default.Visible = ToDoTaskPane.Visible;
            SyncRibbonToggle();
        }

        private void ThisAddIn_Deactivate()
        {
            if (_isShuttingDown) return;
            if (_taskPaneCreated && ToDoTaskPane != null)
                Properties.Settings.Default.Visible = ToDoTaskPane.Visible;
            Properties.Settings.Default.Save();
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            SystemEvents.PowerModeChanged -= OnPowerModeChanged;
            if (_refreshTimer != null) { _refreshTimer.Stop(); _refreshTimer.Dispose(); }
            if (_widthTimer != null) { _widthTimer.Stop(); _widthTimer.Dispose(); }
            if (_itemEventTimer != null) { _itemEventTimer.Stop(); _itemEventTimer.Dispose(); }
            // Application_Quit hat bereits den korrekten Visible-Wert gespeichert —
            // kein Save() mehr wenn über Quit gefahren, sonst überschreibt VSTO-State den echten Wert.
            if (!_isShuttingDown)
                Properties.Settings.Default.Save();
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