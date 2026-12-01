/**
 * @file    FormRecurringOpen.cs
 * @brief   Dialog: einzelnen Termin oder ganze Serie oeffnen/loeschen.
 * @author  Gerhard Lustig <gerhard@lustig.at>
 * @version 1.0.0
 * @date    2026-11-30
 * @history
 *   1.0.0  2026-11-30  Header ergaenzt (keine Codeaenderung).
 */
using System.Windows.Forms;

namespace OutlookM365TodoAddIn.Forms
{
    /// <summary>
    /// Mimic Outlook's popup to open one instance or the whole series
    /// </summary>
    public partial class FormRecurringOpen : Form
    {
        #region "Properties"

        /// <summary>
        /// Whether the user wants to retrieve all instances or not
        /// </summary>
        public bool OpenRecurring
        {
            get { return this.rbtnAll.Checked; }
        }

        /// <summary>
        /// To reuse the form, gets/sets the title
        /// </summary>
        public string Title { get; set; }


        /// <summary>
        /// To reuse the form, gets/sets the message
        /// </summary>
        public string Message { get; set; }

        #endregion "Properties"

        #region "Methods"

        /// <summary>
        /// Load the form
        /// </summary>
        public FormRecurringOpen()
        {
            InitializeComponent();
        }

        /// <summary>
        /// Load the form
        /// </summary>
        /// <param name="sender">Sender</param>
        /// <param name="e">EventArgs</param>
        private void FormRecurringOpen_Load(object sender, System.EventArgs e)
        {
            this.Text = this.Title;
            this.textBox1.Text = this.Message;
        }

        #endregion "Methods"
    }
}
