/**
 * @file    OutlookHelper.cs
 * @brief   Hilfsfunktionen für das Outlook-Objektmodell.
 * @author  Gerhard Lustig <gerhard@lustig.at>
 * @version 1.3.0
 * @date    2026-12-03
 * @history
 *   1.3.0  2026-12-03  ComUtil (Release/ReleaseAll): COM-Objekte per Marshal.ReleaseComObject freigeben —
 *                      genau einmal pro erhaltener Referenz (kein FinalRelease, damit mehrfach gehaltene
 *                      RCWs nicht vorzeitig ungültig werden).
 *   1.2.0  2026-12-01  Unbenutzte Methoden GetRecipentsEmailAddresses() und RoundUp() entfernt
 *                      (stammen aus dem Originalprojekt, keine Aufrufer); unbenutzte usings entfernt.
 *   1.1.0  2026-11-30  GetEmailAddress: PR_SMTP_ADDRESS abgesichert; Fallback über AddressEntry
 *                      (Exchange: PrimarySmtpAddress, sonst Recipient.Address). Liefert "" statt
 *                      Exception, wenn keine Adresse ermittelbar ist.
 *   1.0.0              Ursprungsversion (ohne Header).
 */
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookM365TodoAddIn
{
    public class OutlookHelper
    {
        #region "Variables"

        /// <summary>
        /// Used to retrieve the email address of a contact
        /// </summary>
        private const string PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E";

        #endregion "Variables"

        #region "Methods"

        /// <summary>
        /// Resolves Outlook recipient email address
        /// </summary>
        /// <param name="rcpt">Recipient</param>
        /// <returns>Email address of the contact, empty string if it cannot be resolved</returns>
        public static string GetEmailAddress(Outlook.Recipient rcpt)
        {
            if (rcpt == null) return string.Empty;

            // 1) PR_SMTP_ADDRESS — bei Empfängern ohne diese Eigenschaft wirft GetProperty
            try
            {
                object v = rcpt.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS);
                string s = v as string;
                if (!string.IsNullOrEmpty(s)) return s;
            }
            catch { /* Fallback unten */ }

            // 2) AddressEntry: Exchange-Benutzer → PrimarySmtpAddress
            try
            {
                Outlook.AddressEntry ae = rcpt.AddressEntry;
                if (ae != null && ae.Type == "EX")
                {
                    Outlook.ExchangeUser exu = ae.GetExchangeUser();
                    if (exu != null && !string.IsNullOrEmpty(exu.PrimarySmtpAddress))
                        return exu.PrimarySmtpAddress;
                }
            }
            catch { /* Fallback unten */ }

            // 3) Recipient.Address (bei SMTP-Empfängern bereits die Mailadresse)
            try { return rcpt.Address ?? string.Empty; }
            catch { return string.Empty; }
        }

        #endregion "Methods"
    }
}

namespace OutlookM365TodoAddIn
{
    /// <summary>
    /// COM-Objekte des Outlook-Objektmodells freigeben.
    /// Pro erhaltener Referenz genau ein Aufruf von ReleaseComObject (nicht FinalReleaseComObject):
    /// Wird dasselbe RCW mehrfach gehalten, bleibt es bis zur letzten Freigabe gültig.
    /// </summary>
    internal static class ComUtil
    {
        internal static void Release(object o)
        {
            if (o == null) return;
            try { if (Marshal.IsComObject(o)) Marshal.ReleaseComObject(o); }
            catch { /* bereits freigegeben oder Outlook fährt herunter */ }
        }

        internal static void ReleaseAll<T>(IEnumerable<T> items) where T : class
        {
            if (items == null) return;
            foreach (T o in items) Release(o);
        }
    }
}
