using System;
using System.Collections.Generic;
using System.Globalization;

namespace DrawioOleServer
{
    // Maps the Windows display language onto the bundled draw.io language bundles.
    // draw.io only auto-detects navigator.language on its official hostnames, so
    // our virtual host must pass an explicit lang= URL parameter.
    static class EditorLanguage
    {
        // Keys of window.mxLanguageMap in the bundled draw.io 24.2.5 webapp.
        static readonly HashSet<string> Supported = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "id", "ms", "bs", "bg", "ca", "cs", "da", "de", "et", "en", "es", "eu",
            "fil", "fr", "gl", "it", "hu", "lt", "lv", "nl", "no", "pl", "pt-br",
            "pt", "ro", "fi", "sv", "vi", "tr", "el", "ru", "sr", "uk", "he", "ar",
            "fa", "th", "ko", "ja", "zh", "zh-tw"
        };

        public static string SystemCultureName
        {
            get
            {
                CultureInfo ui = CultureInfo.InstalledUICulture;
                if (ui == null || string.IsNullOrEmpty(ui.Name)) ui = CultureInfo.CurrentUICulture;
                return ui != null && !string.IsNullOrEmpty(ui.Name) ? ui.Name : "en-US";
            }
        }

        public static string Resolve(string cultureName)
        {
            if (string.IsNullOrWhiteSpace(cultureName)) return "en";
            string tag = cultureName.Trim().Replace('_', '-');

            if (tag.StartsWith("zh", StringComparison.OrdinalIgnoreCase))
            {
                if (tag.IndexOf("TW", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    tag.IndexOf("HK", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    tag.IndexOf("MO", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    tag.IndexOf("Hant", StringComparison.OrdinalIgnoreCase) >= 0)
                    return "zh-tw";
                return "zh";
            }
            if (tag.Equals("pt-br", StringComparison.OrdinalIgnoreCase)) return "pt-br";
            if (tag.StartsWith("nb", StringComparison.OrdinalIgnoreCase) ||
                tag.StartsWith("nn", StringComparison.OrdinalIgnoreCase)) return "no";

            if (Supported.Contains(tag)) return tag.ToLowerInvariant();
            int dash = tag.IndexOf('-');
            if (dash > 0)
            {
                string primary = tag.Substring(0, dash).ToLowerInvariant();
                if (Supported.Contains(primary)) return primary;
            }
            return "en";
        }

        public static string ResolveSystem()
        {
            return Resolve(SystemCultureName);
        }
    }
}
