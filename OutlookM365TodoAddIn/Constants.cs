/**
 * @file    Constants.cs
 * @brief   Texte und Konstanten des Add-ins.
 * @author  Gerhard Lustig <gerhard@lustig.at>
 * @version 1.2.0
 * @date    2026-12-01
 * @history
 *   1.2.0  2026-12-01  Unbenutzte usings entfernt.
 *   1.1.0  2026-11-30  Unbenutzte Konstanten entfernt (FollowUp, DonateUrl, WS_EX_TOPMOST, NullYear).
 *   1.0.0              Ursprungsversion (ohne Header).
 */
namespace OutlookM365TodoAddIn
{
    /// <summary>
    /// New class to localize some texts and get some constants, pending proper resource localization
    /// </summary>
    public class Constants
    {
        #region "Variables"

        /// <summary>
        /// Today
        /// </summary>
        public const string Today = "Heute";

        /// <summary>
        /// Yesterday
        /// </summary>
        public const string Yesterday = "Gestern";

        /// <summary>
        /// Tomorrow
        /// </summary>
        public const string Tomorrow = "Morgen";

        /// <summary>
        /// Reply header prefix for the subject
        /// </summary>
        public const string SubjectRE = "RE";

        #endregion "Variables"
    }
}

