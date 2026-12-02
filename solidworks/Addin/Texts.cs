// The add-in's texts. ePDM: English only (the Polish and German tables were removed); the English
// text is the key, as before, so a table for another language can be added back here.

using System.Collections.Generic;
using System.Globalization;

namespace EasyPDM.SolidWorksAddin
{
    internal static class Texts
    {
        // ePDM: English only -- the Polish and German tables were removed. Kept as a lookup so a
        // translation table can be added back in one place.
        private static Dictionary<string, string> Table = null;

        /// Language of SOLIDWORKS; every language shows English now.
        public static void Use(string code) => Table = null;

        public static string T(string english, params object[] values)
        {
            var text = Table != null && Table.TryGetValue(english, out var translated) ? translated : english;
            return values.Length == 0 ? text : string.Format(CultureInfo.CurrentCulture, text, values);
        }

        private static readonly Dictionary<string, string> StatusNames = new Dictionary<string, string>
        {
            ["w_pracy"] = "In progress", ["sprawdzany"] = "Under review", ["wydany"] = "Released", ["anulowana"] = "Cancelled",
        };

        /// An item status code from the server ("w_pracy", ...) in words.
        public static string Status(string code)
        {
            if (string.IsNullOrEmpty(code)) return "";
            if (Table != null && Table.TryGetValue(code, out var translated)) return translated;
            return StatusNames.TryGetValue(code, out var english) ? english : code;
        }
    }
}
