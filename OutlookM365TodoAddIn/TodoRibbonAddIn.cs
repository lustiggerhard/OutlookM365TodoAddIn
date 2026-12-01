/**
 * @file    TodoRibbonAddIn.cs
 * @brief   Ribbon-Toggle zum Ein-/Ausblenden des Task-Pane.
 * @author  Gerhard Lustig <gerhard@lustig.at>
 * @version 1.0.1
 * @date    2026-12-01
 * @history
 *   1.0.1  2026-12-01  Unbenutztes using System entfernt.
 *   1.0.0  2026-11-30  Header ergaenzt (keine Codeaenderung).
 */
using Microsoft.Office.Tools.Ribbon;

namespace OutlookM365TodoAddIn
{
    public partial class TodoRibbonAddIn
    {
        private void TodoRibbonAddIn_Load(object sender, RibbonUIEventArgs e)
        {
            if (Globals.ThisAddIn != null && Globals.ThisAddIn.ToDoTaskPane != null)
                btnToggleTodo.Checked = Globals.ThisAddIn.ToDoTaskPane.Visible;
        }

        private void btnToggleTodo_Click(object sender, RibbonControlEventArgs e)
        {
            if (Globals.ThisAddIn != null && Globals.ThisAddIn.ToDoTaskPane != null)
                Globals.ThisAddIn.ToDoTaskPane.Visible = btnToggleTodo.Checked;
        }
    }
}
